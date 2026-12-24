import threading
import hashlib
from time import perf_counter

import requests 
import time
from email.utils import parsedate_to_datetime
from datetime import timezone
from concurrent.futures import ThreadPoolExecutor, as_completed
import json 
import re 
from docx import Document 
from docx .image .image import Image as DocxImage 
from docx .enum .section import WD_ORIENT 
from docx .enum .text import WD_COLOR_INDEX 
from docx .shared import Pt ,Inches ,Cm 
from docx .oxml import OxmlElement ,parse_xml 
from docx .oxml .ns import qn ,nsdecls 
from datetime import datetime 
from emailandtoken import *
import os 
import sys 
from pathlib import Path 
from types import SimpleNamespace 

CONFIG_DIR =(Path (sys .executable ).resolve ().parent if getattr (sys ,"frozen",False )
else Path (__file__ ).resolve ().parent )
CONFIG_PATH =CONFIG_DIR /"config.json"

def load_config ():
    with CONFIG_PATH .open (encoding ="utf-8")as file :
        data =json .load (file )
    return SimpleNamespace (**{
        section :SimpleNamespace (**values )for section ,values in data .items ()
    })

config = load_config ()

def measure_size(value):
    unit = config.report_settings.page_unit.strip().lower()
    if unit == 'inch': return Inches(value)
    if unit == 'cm': return Cm(value)
    if unit == 'mm': return Cm(value / 10)
    raise ValueError('Unsupported page unit: ' + unit)

def apply_status_highlight (run ,highlight_name ):
    if not highlight_name :
        return 
    highlight =getattr (WD_COLOR_INDEX ,highlight_name .upper (),None )
    if highlight :
        run .font .highlight_color =(highlight )

def set_run_shading (run ,color ):
    if not color :
        return 
    shading =parse_xml (rf'<w:shd {nsdecls ("w")} ' rf'w:fill="{color .upper ()}"/>')
    run ._r .get_or_add_rPr ().append (shading )

def set_cell_color (cell ,color ):
    if not color :return 
    shading =parse_xml (rf'<w:shd {nsdecls ("w")} ' rf'w:fill="{color .upper ()}"/>')
    cell ._tc .get_or_add_tcPr ().append (shading )

def set_repeat_table_header (row ):
    trPr =row ._tr .get_or_add_trPr ()
    tblHeader =OxmlElement ('w:tblHeader')
    tblHeader .set (qn ('w:val'),"true")
    trPr .append (tblHeader )

def map_status (jira_status ,status_mapping ):
    item =status_mapping .get (jira_status .upper ())

    if not isinstance (item ,dict ):
        return {
            "display":jira_status ,
            "color":""
        }

    return {
        "display":item .get ("display",jira_status ),
        "color":item .get ("color","")
    }

def load_status_mapping(logger):
    """Read Jira status mapping without importing pandas/numpy at startup."""
    from openpyxl import load_workbook  # Imported only when generating a report.

    write_log(logger, "Loading status mapping...")
    workbook = load_workbook(config.data_sources.mapping_file, read_only=True, data_only=True)
    try:
        sheet = workbook.active  # pandas.read_excel defaults to the first sheet.
        rows = sheet.iter_rows(values_only=True)
        headers = next(rows, None)
        if headers is None:
            return {}
        header_names = [str(value).strip() if value is not None else "" for value in headers]
        try:
            jira_index = header_names.index("Jira")
            display_index = header_names.index("Export Display")
        except ValueError as error:
            raise ValueError("Status mapping.xlsx requires Jira and Export Display columns") from error

        mapping = {}
        for row in rows:
            # Preserve the existing mapping rules: Jira key uppercased,
            # Export Display as text, highlight from the fourth column.
            # Blank rows are ignored instead of creating a 'NAN' mapping.
            if not any(value is not None for value in row):
                continue
            def text_at(index):
                value = row[index] if index < len(row) else None
                return "nan" if value is None else str(value).strip()
            jira_status = text_at(jira_index).upper()
            export_status = text_at(display_index)
            color_idx = header_names.index("Highlight color") if "Highlight color" in header_names else 3
            color = row[color_idx] if len(row) > color_idx else None
            highlight_color = "" if color is None else str(color).strip()
            mapping[jira_status] = {"display": export_status, "color": highlight_color}
        return mapping
    finally:
        workbook.close()

def adf_to_blocks (node ):
    blocks =[]
    if not node :
        return blocks 
    if isinstance (node ,dict ):
        node_type =node .get ("type")
        # paragraph
        if node_type =="paragraph":
            raw_text =adf_to_text (node )
            text =raw_text.strip()
            if text :
                blocks .append ({
                    "type":"paragraph",
                    "text":text 
                })
            else :
                blocks .append ({
                    "type":"blank"
                })
            return blocks 
            # ordered list
        elif node_type =="orderedList":
            order =(node .get ("attrs",{}).get ("order",1 ))
            for item in node .get ("content",[]):
                text =adf_to_text (item ).strip ()
                if text :
                    blocks .append ({
                        "type":"orderedList",
                        "order":order ,
                        "text":text 
                    })
                order +=1 
            return blocks 

            # image
        elif node_type =="media":
            attrs =node .get ("attrs",{})
            blocks .append ({
                "type":"image",
                "filename":attrs .get ("alt"),
                "id":attrs .get ("id")
            })
            return blocks 
        for child in node .get ("content",[]):
            blocks .extend (adf_to_blocks (child ))

    elif isinstance (node ,list ):
        for item in node :
            blocks .extend (adf_to_blocks (item ))

    return blocks 

_download_state = threading.local()


def _init_download_worker(sessions, lock):
    # Each worker owns its session; sessions are not shared across threads.
    session = requests.Session()
    _download_state.session = session
    with lock:
        sessions.append(session)



def _attachment_identity(attachment):
    return {
        "id": str(attachment.get("id") or ""),
        "url": attachment["content"],
        "size": attachment.get("size"),
    }


def _sha256_file(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


class ReportCancelled(Exception):
    """Raised when the user requests cooperative cancellation."""


def check_cancel(cancel_event):
    if cancel_event is not None and cancel_event.is_set():
        raise ReportCancelled('Report generation cancelled by user.')

def request_with_retry(session, url, *, logger=None, cancel_event=None, **kwargs):
    """Retry only transient HTTP/network errors, with bounded exponential backoff."""
    max_attempts = 3
    for attempt in range(max_attempts):
        check_cancel(cancel_event)
        try:
            response = session.get(url, **kwargs)
            if response.status_code not in (429, 500, 502, 503, 504):
                response.raise_for_status()
                return response
            response.raise_for_status()
        except (requests.Timeout, requests.ConnectionError, requests.HTTPError) as error:
            status = getattr(getattr(error, 'response', None), 'status_code', None)
            transient = isinstance(error, (requests.Timeout, requests.ConnectionError)) or status in (429, 500, 502, 503, 504)
            if not transient or attempt == max_attempts - 1:
                raise
            delay = min(2 ** attempt, 8)
            response = getattr(error, 'response', None)
            if response is not None:
                retry_after = response.headers.get('Retry-After')
                if retry_after:
                    try:
                        delay = max(0, min(float(retry_after), 30))
                    except ValueError:
                        try:
                            delay = max(0, min((parsedate_to_datetime(retry_after) - datetime.now(timezone.utc)).total_seconds(), 30))
                        except (ValueError, TypeError, OverflowError):
                            pass
                response.close()
            write_log(logger, f'Temporary Jira/network error. Retrying in {delay:g}s (attempt {attempt + 2}/{max_attempts}).')
            if cancel_event is not None:
                if cancel_event.wait(delay):
                    check_cancel(cancel_event)
            else:
                time.sleep(delay)

def _download_one_image(email, token, attachment, folder, cancel_event=None):
    filename = attachment["filename"]
    destination = folder / filename
    temporary = destination.with_name(destination.name + ".part")
    try:
        check_cancel(cancel_event)
        with request_with_retry(_download_state.session, attachment["content"], auth=(email, token), cancel_event=cancel_event,
                                         timeout=(10, 60), stream=True) as response:
            response.raise_for_status()
            with temporary.open("wb") as output:
                for chunk in response.iter_content(chunk_size=65536):
                    if chunk:
                        output.write(chunk)
        actual_size = temporary.stat().st_size
        if actual_size == 0:
            raise ValueError(f"Empty image download: {filename}")
        expected_size = attachment.get("size")
        if expected_size is not None and actual_size != int(expected_size):
            raise ValueError(f"Incorrect image size: {filename}")
        digest = _sha256_file(temporary)
        os.replace(temporary, destination)
        return filename, {**_attachment_identity(attachment), "sha256": digest}, "downloaded"
    finally:
        if temporary.exists():
            temporary.unlink()


def download_images_parallel(email, token, reports, logger, progress=None, cancel_event=None):
    check_cancel(cancel_event)
    folder = Path(config.dev_tools.folder)
    folder.mkdir(parents=True, exist_ok=True)
    manifest_path = folder / ".jira_image_cache.json"
    try:
        with manifest_path.open("r", encoding="utf-8") as file:
            manifest = json.load(file)
        if not isinstance(manifest, dict):
            manifest = {}
    except (OSError, ValueError):
        manifest = {}

    attachments = {}
    for report in reports:
        check_cancel(cancel_event)
        for attachment in report["attachments"]:
            filename = attachment.get("filename")
            if not filename or not attachment.get("content"):
                continue
            if filename in (".", "..") or Path(filename).name != filename or "\\" in filename:
                raise ValueError(f"Unsafe attachment filename: {filename}")
            existing = attachments.get(filename)
            if existing and _attachment_identity(existing) != _attachment_identity(attachment):
                raise ValueError(f"Different Jira attachments share filename: {filename}")
            attachments[filename] = attachment
    if not attachments:
        return

    pending = {}
    cached = 0
    for filename, attachment in attachments.items():
        check_cancel(cancel_event)
        destination = folder / filename
        entry = manifest.get(filename)
        identity = _attachment_identity(attachment)
        if (isinstance(entry, dict)
                and all(entry.get(key) == value for key, value in identity.items())
                and entry.get("sha256")
                and destination.is_file()
                and destination.stat().st_size > 0
                and _sha256_file(destination) == entry["sha256"]):
            cached += 1
        else:
            pending[filename] = attachment

    write_log(logger, f"Images: {cached} verified cached, {len(pending)} to download.")
    if progress: progress('images', cached, len(attachments))
    if not pending:
        return

    workers = config.dev_tools.image_download_workers
    if isinstance(workers, bool) or not isinstance(workers, int) or not 1 <= workers <= 8:
        raise ValueError("image_download_workers must be an integer from 1 to 8")
    write_log(logger, f"Image download workers: {workers}")
    sessions = []
    lock = threading.Lock()
    try:
        with ThreadPoolExecutor(max_workers=workers,
                                initializer=_init_download_worker,
                                initargs=(sessions, lock)) as executor:
            futures = {executor.submit(_download_one_image, email, token, attachment, folder, cancel_event): filename
                       for filename, attachment in pending.items()}
            for future in as_completed(futures):
                if cancel_event is not None and cancel_event.is_set():
                    for remaining in futures:
                        remaining.cancel()
                    check_cancel(cancel_event)
                filename, entry, state = future.result()
                manifest[filename] = entry
                write_log(logger, f"{filename}: {state}")
                if progress:
                    cached += 1
                    progress('images', cached, len(attachments))
    finally:
        for session in sessions:
            session.close()
        # Persist successfully downloaded entries even if another download failed.
        temporary_manifest = manifest_path.with_name(manifest_path.name + ".tmp")
        try:
            with temporary_manifest.open("w", encoding="utf-8") as file:
                json.dump(manifest, file, indent=2, ensure_ascii=False)
            os.replace(temporary_manifest, manifest_path)
        finally:
            if temporary_manifest.exists():
                temporary_manifest.unlink()

def adf_to_text (node ):
    if not node :
        return ""
    result =[]
    if isinstance (node ,dict ):
        if node .get ("type")=="text":
            return node .get ("text","")
        for item in node .get ("content",[]):
            result .append (adf_to_text (item ))
        if node .get ("type")=="paragraph":
            result .append ("\n")
        if node .get ("type")=="listItem":
            result .append ("\n")
    elif isinstance (node ,list ):
        for item in node :
            result .append (adf_to_text (item ))
    return "".join (result )

def parse_issue (issue ,status_mapping ):
    fields =issue ["fields"]
    attachments =fields .get ("attachment",[])
    summary =fields ["summary"]
    m =re .search (r"\[PROD issue\]\s*(\d+)\.\s*(.*)",summary )
    if m :
        no =m .group (1 )
        title =m .group (2 )
    else :
        no =""
        title =summary 
    description_adf =fields .get ("description")
    reply_adf =fields .get ("customfield_10402")
    status_info =map_status (fields ["status"]["name"],status_mapping )
    return {
        "no":no ,
        "reportDate":fields .get ("customfield_10785"),
        "reporter":fields .get ("customfield_10360"),
        "status":status_info ["display"],
        "statusColor":status_info ["color"],
        "title":title ,
        "descriptionBlocks":adf_to_blocks (description_adf ),
        "replyBlocks":adf_to_blocks (reply_adf ),
        "attachments":attachments 
    }

def render_blocks (cell ,blocks ,reuse_first_paragraph =False ):
    """Avoid the empty initial paragraph Word creates inside every cell."""
    first =reuse_first_paragraph 
    for block in blocks :
        kind =block .get ("type")
        if first and (kind =="blank"or (kind =="paragraph"and not block .get ("text","").strip ())):
            continue 
        if kind =="image":
            filepath =os .path .join (config.dev_tools.folder ,str (block .get ("filename")or ""))
            if not os .path .isfile (filepath ):
                continue 
        paragraph =cell .paragraphs [0 ]if first else cell .add_paragraph ()
        first =False 
        if kind =="paragraph":
            paragraph .add_run (block .get ("text",""))
        elif kind =="orderedList":
            paragraph .add_run (f"{block ['order']}. {block ['text']}")
        elif kind =="image":
            available =cell .width -Inches (config.report_settings.image_cell_padding )
            if available <=0 :
                raise ValueError ("ImageCellPadding must be less than the cell width")
            image_width =DocxImage .from_file (filepath ).width 
            paragraph .add_run ().add_picture (filepath ,width =min (image_width ,available ))
            # Blank blocks after the first content are intentionally preserved.

def write_log (logger ,msg ):
    if logger :
        logger (msg )

def generate_report (email ,token ,output_file ,logger =None, progress=None, cancel_event=None ):
    global config
    performance_start = perf_counter()
    stage_start = performance_start
    def timing(stage):
        nonlocal stage_start
        now = perf_counter()
        write_log(logger, f"[Performance] {stage}: {now - stage_start:.2f}s")
        stage_start = now

    check_cancel(cancel_event)
    if progress: progress('configuration', 0, 1)
    config = load_config()
    status_mapping =load_status_mapping (logger )
    timing("Load configuration and status mapping")
    if progress: progress('jira', 0, 1)
    write_log (logger ,"Searching Jira...")
    check_cancel(cancel_event)
    with requests.Session() as jira_session:
        response =request_with_retry(jira_session,
    config.data_sources.url ,
    auth =(email ,token ),
    params ={
    "jql":config.data_sources.jql ,
    "maxResults":config.data_sources.max_results ,
    "fields":config.data_sources.data_fields 
    },
    headers ={
    "Accept":"application/json"
    }, timeout=(10, 60), cancel_event=cancel_event, logger=logger
    )
        response.raise_for_status()
        search_data = response.json()
    timing("Jira API request")
    if progress: progress('issues', 0, 1)
    write_log (logger ,f"Found {len (search_data ['issues'])} issues")
    reports =[]
    for issue in search_data["issues"]:
        check_cancel(cancel_event)
        reports.append(parse_issue(issue, status_mapping))
    timing("Parse Jira issues")
    if progress: progress('images', 0, 0)
    # Download independently; all workers finish before Word rendering begins.
    download_images_parallel(email, token, reports, logger, progress=progress, cancel_event=cancel_event)
    timing("Image downloads and cache checks")
    if progress: progress('word', 0, 1)

    if (config.dev_tools.debug ):
        with open ("reports.json","w",encoding ="utf-8")as f :
            json .dump (reports ,f ,indent =2 ,ensure_ascii =False )

    write_log (logger ,f"Saving {output_file }")
    doc =Document ()
    styles =doc .styles 
    styles ["Normal"].font .name =config.report_settings.font_name 
    styles ["Normal"].font .size =Pt (config.report_settings.font_size )
    # page setting
    section =doc .sections [0 ]
    units ={"inch":Inches ,"cm":Cm ,"mm":lambda x :Cm (x /10 )}
    unit =config.report_settings.page_unit .strip ().lower ()
    if unit not in units :
        raise ValueError ("PageUnit must be inch, cm or mm")
    measure =units [unit ]
    orientation =config.report_settings.page_orientation .strip ().lower ()
    if orientation not in ("landscape","portrait"):
        raise ValueError ("PageOrientation must be landscape or portrait")
    section .orientation =WD_ORIENT .LANDSCAPE if orientation =="landscape"else WD_ORIENT .PORTRAIT 
    if (section .page_width >section .page_height )!=(orientation =="landscape"):
        section .page_width ,section .page_height =section .page_height ,section .page_width 
    for side in ("top","bottom","left","right"):
        value =float (config.report_settings.page_margins [side ])
        if value <0 :
            raise ValueError ("Margins cannot be negative")
        setattr (section ,side +"_margin",measure (value ))
    section .gutter =measure (float (config.report_settings.gutter ))
    if config.report_settings.gutter_position .lower ()not in ("left","top"):
        raise ValueError ("GutterPosition must be left or top")
    if config.report_settings.gutter_position .lower ()=="top":
        section ._sectPr .append (OxmlElement ("w:gutterAtTop"))
        # title
    generated_date =datetime .now ().strftime ("%Y-%m-%d")
    title =doc .add_paragraph ()
    run =title .add_run (f"{config.report_settings.report_title } (last updates {generated_date })")
    run .bold =True 
    run .underline =True 
    run .font .name = config.report_settings.font_name
    run .font .size =Pt (config.report_settings.title_font_size )
    # table
    # table setting
    table =doc .add_table (rows =1 ,cols =6 )
    table .style ="Table Grid"
    if len (config.report_settings.table_column_widths )!=len (config.report_settings.table_headers )or any (float (w )<=0 for w in config.report_settings.table_column_widths ):
        raise ValueError ("TableColumnWidths must have six positive widths")
    table .autofit =False 
    for column ,width in zip (table .columns ,config.report_settings.table_column_widths ):
        column .width =Inches (float (width ))
    header =table .rows [0 ].cells 
    # table filling
    for i ,text in enumerate (config.report_settings.table_headers ):
        cell =header [i ]
        cell .text =""
        p =cell .paragraphs [0 ]
        run =p .add_run (text )
        run .bold =True 
    for cell ,width in zip (table .rows [0 ].cells ,config.report_settings.table_column_widths ):
        cell .width =Inches (float (width ))
    set_repeat_table_header (table .rows [0 ])
    # Define the font at style level instead of revisiting every run later.
    table_style = doc.styles["Table Grid"]
    table_style.font.name = config.report_settings.font_name
    table_style.font.size = Pt(config.report_settings.font_size)
    # Cache converted widths once; avoid converting six values per row.
    widths = [measure_size(float(width)) for width in config.report_settings.table_column_widths]
    for report in reports :
        check_cancel(cancel_event)
        row =table .add_row ().cells 
        for cell, width in zip(row, widths):
            cell.width = width
        row [0 ].text =f"{report ['no']}."
        row [1 ].text =str (report ["reportDate"])
        row [2 ].text =str (report ["reporter"])

        status_cell =row [3 ]
        status_cell .text =""
        p =status_cell .paragraphs [0 ]
        run =p .add_run (report ["status"])
        apply_status_highlight (run ,report ["statusColor"])

        cell =row [4 ]
        title_paragraph =cell .paragraphs [0 ]
        title_run =title_paragraph .add_run (report ["title"])
        title_run .bold =True 
        cell .add_paragraph ()
        render_blocks (row [4 ],report ["descriptionBlocks"])
        render_blocks (row [5 ],report ["replyBlocks"],reuse_first_paragraph =True )
    # Normal and Table Grid styles supply the font to all text runs.
    # Explicit bold, underline, highlight and image formatting remain intact.
    timing("Build Word document")
    if progress: progress('save', 0, 1)
    check_cancel(cancel_event)
    doc .save (output_file )
    timing("Save DOCX")
    if progress: progress('complete', 1, 1)
    write_log(logger, f"[Performance] Total generator time: {perf_counter() - performance_start:.2f}s")
    print (f"{output_file } generated")
    write_log (logger ,"Done")
import requests
import json
import re
from docx import Document
from docx.shared import Pt,Inches,Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT,WD_COLOR_INDEX
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement,parse_xml
from docx.oxml.ns import qn,nsdecls
from datetime import datetime
from config import *
from emailandtoken import *
import os
import pandas as pd

def apply_status_highlight(run,highlight_name):
    if not highlight_name:
        return
    highlight = getattr(WD_COLOR_INDEX,highlight_name.upper(),None)
    if highlight:
        run.font.highlight_color = (highlight)

def set_run_shading(run,color):
    if not color:
        return
    shading = parse_xml(rf'<w:shd {nsdecls("w")} 'rf'w:fill="{color.upper()}"/>')
    run._r.get_or_add_rPr().append(shading)

def set_cell_color(cell,color):
    if not color:return
    shading = parse_xml(rf'<w:shd {nsdecls("w")} 'rf'w:fill="{color.upper()}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'),"true")
    trPr.append(tblHeader)

def map_status(jira_status,status_mapping):
    item = status_mapping.get(jira_status.upper(),jira_status)
    if not item:
        return {"display": jira_status,"color": ""}
    return item

def load_status_mapping(logger):
    write_log(logger,"Loading status mapping...")
    df = pd.read_excel(MappingFile)
    mapping = {}
    for _, row in df.iterrows():
        jira_status = str(row["Jira"]).strip().upper()
        export_status = str(row["Export Display"]).strip()
        highlight_color = ""
        if pd.notna(row.iloc[3]):
            highlight_color = str(row.iloc[3]).strip()
        mapping[jira_status] = {"display": export_status,"color": highlight_color}
    return mapping

def adf_to_blocks(node):
    blocks = []
    if not node:
        return blocks
    if isinstance(node, dict):
        node_type = node.get("type")
        # paragraph
        if node_type == "paragraph":
            raw_text = adf_to_text(node)
            text = raw_text.strip()
            if text:
                blocks.append({
                    "type": "paragraph",
                    "text": text
                })
            else:
                blocks.append({
                    "type": "blank"
                })
            return blocks
        # ordered list
        elif node_type == "orderedList":
            order = (node.get("attrs",{}).get("order",1))
            for item in node.get("content",[]):
                text = adf_to_text(item).strip()
                if text:
                    blocks.append({
                        "type": "orderedList",
                        "order": order,
                        "text": text
                    })
                order += 1
            return blocks
            
        # image
        elif node_type == "media":
            attrs = node.get("attrs",{})
            blocks.append({
                "type": "image",
                "filename":attrs.get("alt"),
                "id":attrs.get("id")
            })
            return blocks
        for child in node.get("content",[]):
            blocks.extend(adf_to_blocks(child))

    elif isinstance(node, list):        
        for item in node:
            blocks.extend(adf_to_blocks(item))

    return blocks

def download_images(email,token,report,logger):
    os.makedirs("images",exist_ok=True)
    for attachment in report["attachments"]:
        filename = attachment["filename"]
        filepath = f"{ImageFolder}/{filename}"
        write_log(logger,f"Downloading {filename}")
        if os.path.exists(filepath):
            continue
        r = requests.get(attachment["content"],auth=(email, token))
        with open(filepath,"wb") as f: f.write(r.content)
        print(f"Downloaded {filename}")
        write_log(logger,f"Downloaded {filename}")

def adf_to_text(node):
    if not node:
        return ""
    result = []
    if isinstance(node, dict):
        if node.get("type") == "text":
            return node.get("text", "")
        for item in node.get("content", []):
            result.append(adf_to_text(item))
        if node.get("type") == "paragraph":
            result.append("\n")
        if node.get("type") == "listItem":
            result.append("\n")
    elif isinstance(node, list):
        for item in node:
            result.append(adf_to_text(item))
    return "".join(result)

def parse_issue(issue,status_mapping):
    fields = issue["fields"]
    attachments = fields.get("attachment",[])
    summary = fields["summary"]
    m = re.search(r"\[PROD issue\]\s*(\d+)\.\s*(.*)",summary)
    if m:
        no = m.group(1)
        title = m.group(2)
    else:
        no = ""
        title = summary
    description_adf = fields.get("description")
    reply_adf = fields.get("customfield_10402")
    status_info = map_status(fields["status"]["name"],status_mapping)
    return {
        "no": no,
        "reportDate": fields.get("customfield_10785"),
        "reporter": fields.get("customfield_10360"),
        "status": status_info["display"],
        "statusColor": status_info["color"],
        "title": title,
        "descriptionBlocks":adf_to_blocks(description_adf),
        "replyBlocks": adf_to_blocks(reply_adf),
        "attachments": attachments
    }

def render_blocks(cell,blocks):
    for block in blocks:
        if block["type"] == "paragraph":
            cell.add_paragraph(block["text"])
        elif block["type"] == "orderedList":
            cell.add_paragraph(f"{block['order']}. {block['text']}")
        elif block["type"] == "blank":
            cell.add_paragraph()
        elif block["type"] == "image":
            filepath = (f"images/{block['filename']}")
            if os.path.exists(filepath):
                paragraph = (cell.add_paragraph())
                run = paragraph.add_run()
                run.add_picture(filepath,width=Inches(ImageWidth))

def write_log(logger,msg):
    if logger:
        logger(msg)

def generate_report(email,token,output_file,logger=None):
    status_mapping = load_status_mapping(logger)
    write_log(logger,"Searching Jira...")
    response = requests.get(
        Url,
        auth=(email, token),
        params={
            "jql": jql,
            "maxResults": maxResults,
            "fields":DataFields
        },
        headers={
            "Accept": "application/json"
        }
    )
    search_data = response.json()
    write_log(logger,f"Found {len(search_data['issues'])} issues")
    reports = []
    # download images
    for issue in search_data["issues"]:
        report = parse_issue(issue,status_mapping)
        download_images(email,token,report,logger)
        reports.append(report)

    if(DEBUG):
        with open("reports.json","w",encoding="utf-8") as f:
            json.dump(reports,f,indent=2,ensure_ascii=False)

    write_log(logger,f"Saving {output_file}")
    doc = Document()
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    # page setting
    section = doc.sections[0]
    unit = PageUnit.strip().lower()
    units = {"inch": Inches, "cm": Cm, "mm": lambda value: Cm(value / 10)}
    if unit not in units:
        raise ValueError("PageUnit must be inch, cm, or mm in config.py")
    measure = units[unit]
    orientation = PageOrientation.strip().lower()
    if orientation not in ("landscape", "portrait"):
        raise ValueError("PageOrientation must be landscape or portrait in config.py")
    section.orientation = WD_ORIENT.LANDSCAPE if orientation == "landscape" else WD_ORIENT.PORTRAIT
    if (section.page_width > section.page_height) != (orientation == "landscape"):
        section.page_width, section.page_height = section.page_height, section.page_width
    for side in ("top", "bottom", "left", "right"):
        value = float(PageMargins[side])
        if value < 0:
            raise ValueError(f"PageMargins[{side}] cannot be negative")
        setattr(section, f"{side}_margin", measure(value))
    gutter = float(Gutter)
    if gutter < 0:
        raise ValueError("Gutter cannot be negative")
    section.gutter = measure(gutter)
    gutter_position = GutterPosition.strip().lower()
    if gutter_position not in ("left", "top"):
        raise ValueError("GutterPosition must be left or top in config.py")
    # Word uses left gutter by default; w:gutterAtTop switches it to top.
    sectPr = section._sectPr
    for element in sectPr.findall(qn("w:gutterAtTop")):
        sectPr.remove(element)
    if gutter_position == "top":
        sectPr.append(OxmlElement("w:gutterAtTop"))
    # title
    generated_date = datetime.now().strftime("%Y-%m-%d")
    title = doc.add_paragraph()
    run = title.add_run(f"{ReportTitle} (last updates {generated_date})")
    run.bold = True
    run.underline = True
    run.font.size = Pt(TitleFontSize)
    # table
    # table setting
    table = doc.add_table(rows=1,cols=6)
    table.style = "Table Grid"
    header = table.rows[0].cells
    header[0].text = "No."
    header[1].text = "Report Date"
    header[2].text = "Reporter"
    header[3].text = "Status"
    header[4].text = "Reported Issue and Comment"
    header[5].text = "ASL Reply"
    # table filling
    for i, text in enumerate(TableHeaders):
        cell = header[i]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(text)
        run.bold = True
    set_repeat_table_header(table.rows[0])
    for report in reports:
        row = table.add_row().cells
        row[0].text = f"{report['no']}."
        row[1].text = str(report["reportDate"])
        row[2].text = str(report["reporter"])

        status_cell = row[3]
        status_cell.text = ""
        p = status_cell.paragraphs[0]
        run = p.add_run(report["status"])
        apply_status_highlight(run,report["statusColor"])

        cell = row[4]
        title_paragraph = cell.paragraphs[0]
        title_run = title_paragraph.add_run(report["title"])
        title_run.bold = True
        cell.add_paragraph()
        render_blocks(row[4],report["descriptionBlocks"])
        render_blocks(row[5],report["replyBlocks"])
    doc.save(output_file)
    print(f"{output_file} generated")
    write_log(logger,"Done")
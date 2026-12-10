import requests
import json
import re
from docx import Document
from docx.shared import Pt
from datetime import datetime
from config import *
from emailandtoken import *
from docx.shared import Inches
import os
import pandas as pd
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'),"true")
    trPr.append(tblHeader)

def map_status(jira_status,status_mapping):
    return status_mapping.get(jira_status.upper(),jira_status)

def load_status_mapping():
    df = pd.read_excel(MappingFile)
    mapping = {}
    for _, row in df.iterrows():
        jira_status = str(row["Jira"]).strip().upper()
        export_status = str(row["Export Display"]).strip()
        mapping[jira_status] = export_status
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

def download_images(email,token,report):
    os.makedirs("images",exist_ok=True)
    for attachment in report["attachments"]:
        filename = attachment["filename"]
        filepath = f"{ImageFolder}/{filename}"
        if os.path.exists(filepath):
            continue
        r = requests.get(attachment["content"],auth=(email, token))
        with open(filepath,"wb") as f: f.write(r.content)
        print(f"Downloaded {filename}")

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
    return {
        "no": no,
        "reportDate": fields.get("customfield_10785"),
        "reporter": fields.get("customfield_10360"),
        "status": map_status(fields["status"]["name"],status_mapping),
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



def generate_report(email,token,output_file):
    status_mapping = load_status_mapping()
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
    reports = []
    # download images
    for issue in search_data["issues"]:
        report = parse_issue(issue,status_mapping)
        download_images(email,token,report)
        reports.append(report)

    if(DEBUG):
        with open("reports.json","w",encoding="utf-8") as f:
            json.dump(reports,f,indent=2,ensure_ascii=False)

    doc = Document()
    # page setting
    section = doc.sections[0]
    section.left_margin = Cm(PageMargins["left"])
    section.right_margin = Cm(PageMargins["right"])
    section.top_margin = Cm(PageMargins["top"])
    section.bottom_margin = Cm(PageMargins["bottom"])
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
        row[3].text = str(report["status"])
        cell = row[4]
        title_paragraph = cell.paragraphs[0]
        title_run = title_paragraph.add_run(report["title"])
        title_run.bold = True
        cell.add_paragraph()
        render_blocks(row[4],report["descriptionBlocks"])
        render_blocks(row[5],report["replyBlocks"])
    doc.save(output_file)
    print(f"{output_file} generated")
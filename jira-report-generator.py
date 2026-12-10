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
def adf_to_blocks(node):
    blocks = []
    if not node:
        return blocks
    if isinstance(node, dict):
        node_type = node.get("type")
        if node_type == "paragraph":
            text = adf_to_text(node).strip()
            if text:
                blocks.append({"type": "text","content": text})
        elif node_type == "media":
            attrs = node.get("attrs", {})
            blocks.append({
                "type": "image",
                "filename": attrs.get("alt"),
                "id": attrs.get("id")
            })

        for child in node.get("content", []):
            blocks.extend(adf_to_blocks(child))
    elif isinstance(node, list):
        for item in node:
            blocks.extend(adf_to_blocks(item))
    return blocks

def download_images(report):
    os.makedirs("images",exist_ok=True)
    for attachment in report["attachments"]:
        filename = attachment["filename"]
        filepath = (f"images/{filename}")
        if os.path.exists(filepath):
            continue
        r = requests.get(attachment["content"],auth=(EMAIL, TOKEN))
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

def find_images(node):
    images = []
    if isinstance(node, dict):
        if node.get("type") == "media":
            attrs = node.get("attrs", {})
            images.append({
                "id": attrs.get("id"),
                "filename": attrs.get("alt"),
                "width": attrs.get("width"),
                "height": attrs.get("height")
            })
        for child in node.get("content", []):
            images.extend(
                find_images(child)
            )
    elif isinstance(node, list):
        for item in node:
            images.extend(find_images(item))
    return images

def parse_issue(issue):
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
        "status": fields["status"]["name"],
        "title": title,
        "descriptionBlocks":adf_to_blocks(description_adf),
        
        # text
        # "descriptionText": adf_to_text(description_adf),
        "replyText": adf_to_text(reply_adf),

        # images
        # "descriptionImages": find_images(description_adf),
        "attachments": attachments
    }

response = requests.get(
    "https://ecms.atlassian.net/rest/api/3/search/jql",
    auth=(EMAIL, TOKEN),
    params={
        "jql": jql,
        "maxResults": 100,
        "fields":
            "summary,status,description,"
            "attachment,"
            "customfield_10785,"
            "customfield_10360,"
            "customfield_10402"
    },
    headers={
        "Accept": "application/json"
    }
)
search_data = response.json()
reports = []
for issue in search_data["issues"]:
    report = parse_issue(issue)
    download_images(report)
    reports.append(report)

with open("reports.json","w",encoding="utf-8") as f:
    json.dump(reports,f,indent=2,ensure_ascii=False)
doc = Document()
generated_date = datetime.now().strftime("%Y-%m-%d")
doc.add_heading(f"UGCS APWMS Production Issue Log ({generated_date})",level=1)
table = doc.add_table(rows=1,cols=6)
table.style = "Table Grid"
header = table.rows[0].cells
header[0].text = "No."
header[1].text = "Report Date"
header[2].text = "Reporter"
header[3].text = "Status"
header[4].text = "Reported Issue and Comment"
header[5].text = "ASL Reply"
for report in reports:
    row = table.add_row().cells
    row[0].text = f"{report['no']}."
    row[1].text = str(report["reportDate"])
    row[2].text = str(report["reporter"])
    row[3].text = str(report["status"])
    # issue_text = (report["title"]+ "\n\n"+ report["descriptionText"])
    cell = row[4]
    title_paragraph = cell.paragraphs[0]
    title_run = title_paragraph.add_run(report["title"])
    title_run.bold = True
    for block in report["descriptionBlocks"]:
        if block["type"] == "text":
            cell.add_paragraph(block["content"])
        elif block["type"] == "image":
            filepath = (f"images/{block['filename']}")
            if os.path.exists(filepath):
                paragraph = (cell.add_paragraph())
                run = paragraph.add_run()
                run.add_picture(filepath,width=Inches(3.5))
    row[5].text = report["replyText"]

doc.save("Production_Issue_Log.docx")
print("Production_Issue_Log.docx generated")
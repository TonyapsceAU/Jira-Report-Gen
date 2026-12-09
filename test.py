import requests
import json
import re
from docx import Document
from docx.shared import Pt
from datetime import datetime
from config import *
from emailandtoken import *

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

        # text
        "descriptionText": adf_to_text(description_adf),
        "replyText": adf_to_text(reply_adf),

        # images
        "descriptionImages": find_images(description_adf),
    }

response = requests.get(
    "https://ecms.atlassian.net/rest/api/3/search/jql",
    auth=(EMAIL, TOKEN),
    params={
        "jql": jql,
        "maxResults": 100,
        "fields":
            "summary,status,description,"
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
    reports.append(parse_issue(issue))
# with open("reports.json","w",encoding="utf-8") as f:
#     json.dump(reports,f,indent=2,ensure_ascii=False)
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
    issue_text = (report["title"]+ "\n\n"+ report["descriptionText"])
    row[4].text = issue_text
    row[5].text = report["replyText"]

doc.save("Production_Issue_Log.docx")
print("Production_Issue_Log.docx generated")
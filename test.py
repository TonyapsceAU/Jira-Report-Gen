import requests
import json
import re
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
            result.append(
                adf_to_text(item)
            )

        if node.get("type") == "paragraph":
            result.append("\n")

        if node.get("type") == "listItem":
            result.append("\n")

    elif isinstance(node, list):

        for item in node:
            result.append(
                adf_to_text(item)
            )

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
            images.extend(
                find_images(item)
            )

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

        # raw backup
        "description": description_adf,
        "reply": reply_adf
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
    reports.append(
        parse_issue(issue)
    )

with open(
    "reports.json",
    "w",
    encoding="utf-8"
) as f:
    json.dump(
        reports,
        f,
        indent=2,
        ensure_ascii=False
    )


# response = requests.get(
#     "https://ecms.atlassian.net/rest/api/3/search/jql",
#     auth=(EMAIL, TOKEN),
#     params={
#         "jql": jql,
#         "maxResults": 1,
#         "fields":
#             "summary,status,description,"
#             "customfield_10785,"
#             "customfield_10360,"
#             "customfield_10402"
#     },
#     headers={
#         "Accept": "application/json"
#     }
# )
# print(
#     json.dumps(
#         response.json(),
#         indent=2
#     )
# )



# response = requests.get(
#     "https://ecms.atlassian.net/rest/api/3/search/jql",
#     auth=(EMAIL, TOKEN),
#     params={
#         "jql": jql,
#         "maxResults": 100
#     },
#     headers={
#         "Accept": "application/json"
#     }
# )
# search_data = response.json()
# print(
#     json.dumps(
#         search_data["issues"][0],
#         indent=2,
#         ensure_ascii=False
#     )
# )
# reports = []
# for issue in search_data["issues"]:
#     issue_id = issue["id"]
#     detail_response = requests.get(
#         f"https://ecms.atlassian.net/rest/api/3/issue/{issue_id}",
#         auth=(EMAIL, TOKEN),
#         headers={
#             "Accept": "application/json"
#         }
#     )

#     if detail_response.status_code != 200:
#         print(
#             f"Failed: {issue_id}"
#         )
#         continue

#     report = parse_issue(
#         detail_response.json()
#     )

#     reports.append(report)
# with open(
#     "reports.json",
#     "w",
#     encoding="utf-8"
# ) as f:
#     json.dump(
#         reports,
#         f,
#         indent=2,
#         ensure_ascii=False
#     )


# # print(response.status_code)
# # print(response.text)
# for each issue_id in response : 
#     response = requests.get(
#         f"https://ecms.atlassian.net/rest/api/3/issue/{issue_id}",
#         auth=(EMAIL, TOKEN),
#         headers={
#             "Accept": "application/json"
#         }
#     )
#     data = response.json()
#     report = parse_issue(data)
#     # add to report






    # print(report["descriptionText"])
    # print()
    # print(report["replyText"])
    # print()
    # print(report["descriptionImages"])
    # with open(
    #     "UGCS-1520-report.json",
    #     "w",
    #     encoding="utf-8"
    # ) as f:
    #     json.dump(
    #         report,
    #         f,
    #         indent=2,
    #         ensure_ascii=False
    #     )
    # print(
    #     json.dumps(
    #         report["descriptionImages"],
    #         indent=2
    #     )
    # )




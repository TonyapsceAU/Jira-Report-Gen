jql = """project = UGCS AND labels = production-support ORDER BY summary ASC, Rank ASC"""
maxResults = 100
IssueReport = {
    "no": "",
    "reportDate": "",
    "reporter": "",
    "status": "",
    "title": "",
    "description": "",
    "reply": ""
}
DEBUG = False
PageMargins = {"top":1.0,"bottom":1.0,"left":0.8,"right":0.8}
MappingFile = "Status mapping.xlsx"
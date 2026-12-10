Url = "https://ecms.atlassian.net/rest/api/3/search/jql"
jql = """project = UGCS AND labels = production-support ORDER BY summary ASC, Rank ASC"""
maxResults = 100
DataFields = "summary,status,description,attachment,customfield_10785,customfield_10360,customfield_10402"
DEBUG = False
PageMargins = {"top":1.0,"bottom":1.0,"left":0.8,"right":0.8}
MappingFile = "Status mapping.xlsx"
ImageFolder = "images"
ImageWidth = 3.5
ReportTitle = "UGCS APWMS Production Issue Log"
TitleFontSize = 11
TableHeaders = [
    "No.",
    "Report Date",
    "Reporter",
    "Status",
    "Reported Issue and Comment",
    "ASL Reply"
]
SETTINGS_FILE = "settings.json"
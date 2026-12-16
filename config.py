Url = "https://ecms.atlassian.net/rest/api/3/search/jql"
jql = """project = UGCS AND labels = production-support ORDER BY summary ASC, Rank ASC"""
DataFields = "summary,status,description,attachment,customfield_10785,customfield_10360,customfield_10402"
maxResults = 100
MappingFile = "Status mapping.xlsx"
SETTINGS_FILE = "settings.json"
ImageFolder = "images"
TableHeaders = [
    "No.",
    "Report Date",
    "Reporter",
    "Status",
    "Reported Issue and Comment",
    "ASL Reply"
]


PageOrientation = "landscape"  # Options: "landscape" or "portrait"
ReportTitle = "UGCS APWMS Production Issue Log"
TitleFontSize = 11
PageMargins = {"top":1.0,"bottom":1.0,"left":0.8,"right":0.8}
ImageWidth = 3.5





DEBUG = False
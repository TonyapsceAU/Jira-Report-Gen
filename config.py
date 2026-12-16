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


ReportTitle = "UGCS APWMS Production Issue Log"
FontName = "Calibri"
FontSize = 11
TitleFontSize = 11
# Images automatically fit their table column
ImageCellPadding = 0.16
# Page Settings
PageOrientation = "landscape"  # Options: "landscape" or "portrait"
# Unit: "inch", "cm", or "mm"
PageUnit = "inch"
# Margins
PageMargins = {
    "top": 0.32,
    "bottom": 0.32,
    "left": 0.39,
    "right": 0.39
}
TableColumnWidths = [
    0.52,  # No.
    0.62,  # Report Date
    0.76,  # Reporter
    1.00,  # Status
    3.79,  # Reported Issue and Comment
    3.79   # ASL Reply
]
# Gutter
Gutter = 0.0
GutterPosition = "left"




DEBUG = False
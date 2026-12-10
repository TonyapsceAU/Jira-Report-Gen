專案：
UGCS APWMS

Project Key：
UGCS

# road map
lay out 
    2) the paper have thinner border so that table is wider. 
    3)add the layout of the discription base on the json, e.g. orderedList

.env
    delete curretn token and create new
    mapping file
    首次執行要求輸入
        EMAIL = input("Jira Email: ")
        TOKEN = input("Jira API Token: ")
use IssueReport ot config the content
crete a paramiter.json
add requirement file to auto install requred lib
    requests
    python-docx
    pandas openpyxl


# Setup
1. Copy emailandtoken_template.py
   to emailandtoken.py
2. Generate Jira API Token
3. Fill in:
EMAIL = "your-email"
TOKEN = "your-token"
4. Run:
python test.py
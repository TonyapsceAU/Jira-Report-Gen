# Jira Report Generator

## Project Information

**Project:** UGCS APWMS

**Project Key:** UGCS

---

# Overview

Jira Report Generator is a Windows desktop tool that automatically generates the **UGCS APWMS Production Issue Log** report from Jira issues.

The tool:

- Connects to Jira using Jira REST API
- Retrieves issues from the configured JQL query
- Applies status mapping from Excel
- Downloads issue attachments and images
- Preserves issue description layout where possible
- Generates a formatted Microsoft Word report (.docx)

---

# Development Setup

## Install Required Libraries

```bash
pip install -r requirements.txt
```

Required libraries:

```text
requests
python-docx
pandas
openpyxl
```

---

# Build EXE

## Install PyInstaller

```bash
pip install pyinstaller
```

## Build

Double-click `build.bat` to build the executable.

Alternatively, run:

```bash
python -m PyInstaller --onefile --windowed --name "Jira Report Generator" main.py
```

Output:

```text
dist/
└── Jira Report Generator.exe
```

## Cleanup

Two batch files are available for cleaning generated files.

### 1. buildClear.bat

Double-click `buildClear.bat` to remove PyInstaller build files.

The following items will be deleted:

- `build/` folder
- `dist/` folder
- All `.spec` files in the project root

**Note:** This will also delete the generated EXE inside the `dist/` folder.

### 2. GenDatasClear.bat

Double-click `GenDatasClear.bat` to remove generated report data.

The following items will be deleted:

- `images/` folder and all its contents
- All `.docx` files in the project root

The script will ask for confirmation before deleting files.

### Cleanup Summary

| Batch File | Files / Folders Removed |
|---|---|
| `buildClear.bat` | `build/`, `dist/`, `*.spec` |
| `GenDatasClear.bat` | `images/`, `*.docx` |

**Warning:** Deleted files cannot be recovered through these scripts. Back up important reports before running cleanup.

---

# Obtain a Jira API Token

Before using the tool, create a Jira API Token.

## Steps

1. Log in to your Jira account.
2. Open **Account Settings**.
3. Select **Security**.
4. Open **API Tokens**.
5. Click **Create and manage API tokens**.
6. Click **Create API token**.
7. Enter a token name.
8. Select an expiry date.

**Note:** Atlassian currently limits token expiry to a maximum of one year.

9. Create the token.
10. Copy the token immediately and store it securely.

**Important**

Once the token creation window is closed, the token cannot be viewed again.

If the token is lost, it must be revoked and recreated.

---

# User Guide

## Download

Download:

```text
jira-report-gen.zip
```

## Extract

Unzip the package to a local folder.

Example:

```text
C:\Tools\Jira Report Generator\
```

---

## Launch

Double-click:

```text
Jira Report Generator.exe
```

---

## First Time Setup

On first launch:

1. Enter your Jira email address.
2. Enter your Jira API Token.
3. Enter the output report file name.

Example:

```text
Production_Issue_Log.docx
```

The email and token are saved locally and only need to be entered once.

---

## Generate Report

1. Click **Generate Report**.
2. Wait for the process to complete.

Progress messages will appear in the log area.

Example:

```text
Loading status mapping...
Searching Jira...
Found 39 issues
Downloading image-20261209-032418.png
Generating DOCX...
Done
```

---

## Output

Generated report:

```text
Production_Issue_Log.docx
```

The report will contain:

- Issue Number
- Report Date
- Reporter
- Status
- Reported Issue and Comment
- Images
- ASL Reply

---

# Files

## Status mapping.xlsx

Controls:

- Jira Status Mapping
- Export Display Status
- Status Highlight Colour

Changes to this file take effect automatically when a new report is generated.

---

## settings.json

Stores:

- Jira Email
- Jira API Token

This file is generated automatically after first use.

Do not share this file with other users.

---

# Troubleshooting

## Invalid Jira API Token

Symptoms:

```text
401 Unauthorized
```

Actions:

1. Verify the token is correct.
2. Create a new token if the current token has expired.
3. Update the saved token in the application.

---

## Status Mapping Not Applied

Check:

```text
Status mapping.xlsx
```

Verify:

- Jira Status values match Jira exactly.
- Highlight values are valid.
- Excel file is located beside the executable.

---

## Report Not Generated

Check:

- Jira Email
- Jira API Token
- Internet connection
- Jira permissions
- Output file is not already opened in Microsoft Word

---

# Version


# road map 


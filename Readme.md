# Jira Report Generator (v1.34.0)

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

# Configuration Editor (Phase 2)

The desktop application has two main tabs: **Generate Report** and **Configuration**. Generate Report retains the Jira Email, API Token, output filename, and progress log. Configuration has three tabs:

## Data Sources

Jira API URL, JQL query, maximum results, requested fields, and Status Mapping filename. These settings are **read-only by default**. Select **Unlock Advanced Settings** to edit them. Incorrect values may prevent Jira retrieval.

## Report Settings

Edit report title, font name, font sizes, page orientation, measurement unit, margins, gutter, gutter position, six column widths, table headers, and image padding.

- Margins and gutter use the selected page unit (`inch`, `cm`, or `mm`).
- Column widths and image padding use the selected page unit, just like margins and gutter.
- Switching between `inch`, `cm`, and `mm` automatically converts all dimensions while preserving their physical sizes.
- Images automatically shrink to fit the available width in their table cell while preserving aspect ratio.

## Dev Tools

- **Debug Mode:** Enable or disable debug output.
- **Folder:** Set the attachment/cache directory (`dev_tools.folder`, default: `attachments`).
- **Image Download Workers:** Set concurrent attachment downloads from **1 to 8** (default: **4**).
- **Build EXE:** Run `build.bat` from Python source mode (Windows only).
- **Credential Settings File:** Set the filename used for locally saved Jira credentials.
- **Clear Build Files:** Delete `build/`, `dist/`, and root-level `*.spec` files.
- **Clear Generated Data:** Delete the configured attachment folder (normally `attachments/`) and root-level `*.docx` files.

Cleanup actions request confirmation and permanently delete matching files. Back up important files first.

## Attachment Handling and Performance

- **Parallel Image Downloads:** Download multiple attachments concurrently; configure 1–8 workers in Dev Tools (default 4).
- **HTTP Connection Reuse:** Each download worker reuses its own `requests.Session()`.
- **Image Caching:** Verified attachments are reused using Jira metadata and SHA-256 checks. The cache manifest is stored in the configured attachment folder.
- **Word Report Optimization:** Reduce repeated font formatting and column-width calculations.
- **Performance Monitoring:** Log time spent on Jira API, issue parsing, attachment processing, Word creation, and DOCX saving.
- **Generation Timer:** Show the total time in the GUI log and completion dialog.
- **Optional Attachment Cleanup:** The **Delete attachments after generation** checkbox is off by default. When enabled, it deletes the configured attachment folder after a successful report. Hover over the checkbox for a short explanation. Deleting the folder also removes the image cache.

## Save, Reset, Restore Defaults

1. Open **Configuration** and select the relevant tab.
2. Edit the desired values.
3. Click **Save Settings** to validate and write `config.json`.
4. The saved settings take effect when the next report is generated.

- **Reset Changes:** Discard unsaved edits and return to the last saved settings in the current UI session.
- **Restore Defaults:** Load `config_defaults.json` into the form; review the values and click **Save Settings** to apply them.
- Invalid values such as negative margins, nonpositive column widths, or worker counts outside 1–8 are rejected.
- **Unsaved changes reminder:** When changing configuration tabs, leaving Configuration, or closing the application, choose **Save**, **Discard**, or **Cancel**.

## Configuration Files

| File | Purpose |
|---|---|
| `config.json` | Editable data sources, report settings, and developer tools. |
| `config_defaults.json` | Original values used by Restore Defaults. |
| `settings.json` | Jira email only. API token is stored in Windows Credential Manager after successful migration. Do not share old backups containing tokens. |
| `Status mapping.xlsx` | Jira status mapping, display values, and highlight colours. |

The updated report generator and Phase 2 UI no longer require `config.py`. Keep a backup until the migration is verified. Use the current `ui.py` when running or building.

---


## v1.34.0: New Features and Usage

### Updated Status Mapping
Use an Excel workbook with columns **`Jira`**, **`Export Display`**, and **`Highlight color`**. Jira status values map to the report display text; supported highlight names correspond to `python-docx` `WD_COLOR_INDEX` values, such as `TURQUOISE` or `BRIGHT_GREEN`. A blank highlight means no highlight. Mapping is loaded when generating a report. **Note:** The current loader still falls back to column D if the highlight header is missing; check the workbook before running.

### Secure API Token Storage
- The application uses **Windows Credential Manager** for the Jira API token and saves the email in `settings.json`.
- If an old `settings.json` contains a plaintext `token`, the application attempts to migrate it on startup. Only after secure storage succeeds is the token removed from JSON.
- If migration fails, the old file is retained and a warning is shown. Do not delete it until migration has been verified.
- Old Git commits, ZIP archives, and backups are not automatically sanitized. Rotate any token that was exposed.
- Source builds require `credential_store.py`; this mechanism is Windows-specific.

### Generate Report: Background Execution and Progress
1. Enter Jira Email, API Token, and a `.docx` filename.
2. Select an **Output Folder** with **Browse**. The folder preference is saved automatically.
3. Click **Generate Report**. The button is disabled while the background worker runs.
4. Watch the **Progress Bar** and log. The progress percentage is stage-based; attachment counts reflect actual completed or verified cached images.
5. On success, the application displays a **Report Generated** popup with elapsed time and output path. Click **OK** to open the DOCX automatically.
6. Use **Open Report** to reopen the latest successful output.

**Cancel:** Click **Cancel** to request cooperative cancellation. The application stops at a safe checkpoint; a current Jira request, attachment read, or DOCX save may take time to finish. A cancelled run does not auto-open the report or perform optional attachment cleanup.

### Error Handling
Transient network failures and HTTP 429/500/502/503/504 responses are retried up to **3 attempts**, using bounded exponential backoff and `Retry-After` when available. Requests use connection/read timeouts. HTTP 401/403 errors are reported as authentication/permission problems without automatic retries. For a DOCX permission error, close the file in Microsoft Word and retry.

### Dark Mode
Use the **Dark Mode** checkbox on the Generate Report page to switch themes immediately. The preference is saved automatically. Native Windows dialogs may continue using the Windows system theme.

### UI Preferences in `config.json`
Add or retain the following inside the existing `ui_preferences` object; do not replace other configuration sections:

```json
"ui_preferences": {
  "delete_attachments_after_generation": false,
  "output_folder": "C:\\Reports",
  "dark_mode": false,
  "version": "1.34.0"
}
```

The attachment-cleanup checkbox deletes the configured attachment/cache folder **only after successful report generation**. Its preference, the output folder, and Dark Mode are auto-saved without pressing **Save Settings**.

### Verification Before Release
- Confirm Windows Credential Manager migration and restart behavior.
- Generate a report with the updated mapping workbook and verify status highlights.
- Check background UI responsiveness, progress, cancel behavior, output folder, completion popup, and both opening methods.
- Test light/dark themes and preservation of preferences after Save Settings.
- The current Word-generation progress does not report each issue row, and the legacy `emailandtoken` import should be reviewed.
- **Windows EXE end-to-end regression testing has not yet been completed.**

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

Release output:

```text
dist/
├── Jira Report Generator/
│   ├── Jira Report Generator.exe
│   ├── Status mapping.xlsx
│   ├── config.json
│   └── config_defaults.json
└── Jira Report Generator.zip
```

The ZIP contains the release folder for distribution.

**EXE deployment:** Place `config.json`, `config_defaults.json`, and `Status mapping.xlsx` beside `Jira Report Generator.exe`. These JSON files remain editable without rebuilding the EXE. Rebuild the EXE when Python code changes.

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

- configured attachment folder (`attachments/` by default) and all its contents
- All `.docx` files in the project root

The script will ask for confirmation before deleting files.

### Cleanup Summary

| Batch File | Files / Folders Removed |
|---|---|
| `buildClear.bat` | `build/`, `dist/`, `*.spec` |
| `GenDatasClear.bat` | configured attachment folder, `*.docx` |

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

The Jira email is stored in `settings.json`. The API token is stored in Windows Credential Manager. On first launch, an existing plaintext token is migrated when credential storage succeeds.

---

## Edit Configuration

Open the **Configuration** tab, choose **Data Sources**, **Report Settings**, or **Dev Tools**, then click **Save Settings**. See the Configuration Editor section above.

## Generate Report

1. Click **Generate Report**.
2. Wait for the process to complete.

Progress messages will appear in the log area.

Example:

```text
Loading status mapping...
Searching Jira...
Found 39 issues
Images: 15 verified cached, 5 to download.
[Performance] Image downloads and cache checks: 4.50s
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

## Performance Benchmark / 效能測試

| Version / 版本 | Total Time / 總時間 |
|---|---:|
| Original / 原始版本 | 40.22 s |
| Parallel Image Downloads / 並行圖片下載 | 12.40 s |

**Measured time reduction / 實測時間減少：約 69.2%。** Actual performance depends on Jira response time, network conditions, attachment sizes, and cache state.

## 繁體中文快速指南

### 效能改善

- **並行圖片下載：** Dev Tools 可設定 1–8 個 Workers，預設 4 個。
- **HTTP 連線重用：** 減少重複建立連線的時間。
- **圖片快取：** 使用 Jira 附件資料及 SHA-256 驗證，避免重複下載。
- **Word 報告優化：** 減少重複格式設定及欄寬計算。
- **效能監測及計時器：** Log 會顯示各處理階段及總生成時間。

### 設定及操作

1. 在 **Generate Report** 輸入 Jira Email、API Token 及輸出檔名。
2. 在 **Configuration** 的 Data Sources、Report Settings、Dev Tools 修改設定，再按 **Save Settings**。
3. 切換設定分頁或關閉程式時，如有未儲存修改，會提示 **Save / Discard / Cancel**。
4. 切換 inch、cm、mm 時，Margins、Gutter、欄寬及圖片 Padding 會自動換算，保持實際尺寸。
5. 勾選 **Delete attachments after generation** 可在報告成功生成後清除附件及快取；預設關閉，下次需重新下載。
6. **Dev Tools** 提供 Build EXE、Clear Build Files、Clear Generated Data；刪除前請備份重要資料。

### 發佈方式

執行 `build.bat` 後，`dist/` 會包含 `Jira Report Generator/` 及同名 ZIP。EXE 旁需保留 `config.json`、`config_defaults.json`、`Status mapping.xlsx`。修改 JSON 設定無需重新 Build EXE。

---

# Version

Current version: **v1.34.0**, configured in `config.json` under `ui_preferences.version`.

# Roadmap

Complete Windows regression tests, mapping validation, and granular Word-row progress. 
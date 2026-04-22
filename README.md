# Developer Hours Dashboard (Google Apps Script)

Single-file dashboard for **Google Sheets**: reads a **`Progress`** tab and builds separate sheets for KPIs, weekly hours (heatmap), charts, developer/category breakdowns, and data-quality checks. The script **does not modify** the Progress sheet.


## Requirements

- Google Sheet with a tab named **`Progress`** (see column layout below).
- Apps Script project bound to that spreadsheet (or copy `code.gs` into **Extensions → Apps Script**).

## Progress sheet columns

The script expects columns (0-based indices in `CFG.COLS`):

| Index | Field |
|------:|--------|
| 0 | Trainer / developer |
| 1 | Date |
| 2 | Hours |
| 3 | Category |
| 4 | Gym |
| 6 | Task |
| 7 | Supporting document (link) |
| 8 | Deliverables |
| 9 | PR link (if any) |

Row 1 is treated as headers; data starts at row 2.

## How to install

1. Open your spreadsheet.
2. **Extensions → Apps Script** → delete default `Code.gs` content if present.
3. Paste the contents of **`code.gs`** (or rename the file to match your project).
4. Save (**Ctrl+S**), then **close the editor** and **reload** the spreadsheet.
5. Authorize the script the first time you run it.

## How to use

Use the **📊 Dashboard** custom menu:

| Action | Purpose |
|--------|---------|
| **Generate All Tabs** | First run: creates Overview, Weekly Hours, Visualizations, Developer View, Category View, Data Quality, and Config. |
| **Refresh All Tabs** | Rebuilds every dashboard tab from current Progress data. |
| **Refresh Individual Tab** | Updates one tab (e.g. after a small edit). |

**⚙️ Config** tab: underperformance threshold (hrs/week) and heatmap max hours — used by Developer View and Weekly Hours.

## Data quality rules

- **PR link & supporting document:** a row counts toward that quality bucket only when **both** fields are empty. If either is filled, that row is **not** flagged for missing PR/doc evidence.
- Other checks: invalid hours, invalid dates, duplicate rows (same trainer/date/hours/category).

## Maintainer line

Tab subtitles include `CFG.MANAGED_BY` (default: attribution for Saad Aslam). Edit the constant at the top of `code.gs` if you fork the project.

## Version

See header comment in `code.gs` (e.g. v2.0 — separated tabs architecture).


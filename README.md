# TPERP-Interpretive-Contacts-Data-Entry
R Shiny tool for entering volunteer interpretive contacts in the intertidal zone at CABR from paper data sheets. It also produces monthly, quarterly and yearly summaries.

## Files
* **`Interpretive_Contacts_Data_Entry.R`**: the Shiny app (UI + server).
* **`www/background_ducks.webp`**: background image. Change `BACKGROUND_IMAGE` / `BACKGROUND_OPACITY` at the top of the script to swap it or make it more or less faint.
* **`data/`**: local data folder. **It is git-ignored**, so names and counts never go to GitHub (only an empty `data/.gitkeep` is committed so the folder exists).
  * `data/TPERP_VIP_Name_List.xlsx`: volunteer names, one per row in the **first column** (`Last, First`). A header row such as `Volunteer` is skipped. If this exact file name isn't found, the app uses the newest `*Name_List*.xlsx` in `data/`.
  * `data/TPERP_Interpretive_Contacts_Master.xlsx`: the master workbook. The app creates it on the first submit and rewrites it after every change.

## Prerequisites
```r
install.packages(c("shiny", "openxlsx"))
```

## Getting Started
1. Copy the volunteer name list into `data/` as `TPERP_VIP_Name_List.xlsx`.
2. Open `TPERP-Interpretive-Contacts-Data-Entry.Rproj` in RStudio, so the working directory is the project folder.
3. Open `Interpretive_Contacts_Data_Entry.R` and click **Run App**.

## Entering a Paper Sheet
1. **Full Name**: click the box (or it's already focused) and type any part of the name, e.g. `smi`, `john` or `smi jo` for "Smith, John". Press **Enter** or **Tab** to choose the highlighted name.
2. **Date**: set it once per sheet. It **stays set** after each submit.
3. **Counts**: fill in Rover, Table, Zone 1, Zone 1/2, Zone 2 and Zone 2/3. A blank box counts as 0. The running **Total Contacts** updates as you type.
4. Click **Submit Entry**. The name and counts clear, and the cursor jumps back to the name box for the next row.

The **Data Entry** tab shows the **last 5 entries** in the master file and every row **entered this session**.

### Validation
* A volunteer name and a valid date are required. Future dates are blocked.
* Counts must be whole numbers, 0 or greater, and at least one count must be above 0.
* If the same volunteer already has an entry on that date, the row is still saved, but an orange **duplicate warning** appears.

### Delete Last Row
**Delete Last Row** shows the most recently entered row and asks for confirmation. It then removes that row from the app and from the Excel file. You can click it repeatedly to undo several rows.

## Master Excel Workbook Tabs
| Tab | Contents |
|---|---|
| `Data` | Raw rows: Full Name, Date, Rover, Table, Zone 1, Zone 1/2, Zone 2, Zone 2/3, Total Contacts, Entered On |
| `Monthly_Summary` | Per month: # entries, # unique volunteers, each count column and Total Contacts |
| `Quarterly_Summary` | The same totals per quarter |
| `Yearly_Summary` | The same totals per year |
| `Volunteer_Summary` | Totals per volunteer per year |

The same summaries appear as tabs inside the app. The Volunteer Summary tab has a name filter.

## Settings (top of the script)
* `COUNT_COLUMNS`: the count columns on the paper sheet. Add, remove or rename them here. The inputs, Excel columns and summaries all follow.
* `USE_FISCAL_YEAR`: `FALSE` (default) uses calendar quarters and years (Q1 = Jan–Mar). `TRUE` uses the federal fiscal year (FY starts Oct 1; Q1 = Oct–Dec).
* `MASTER_FILE` / `VOLUNTEER_FILE`: file names inside `data/`.

## Adding a New Volunteer
Add the name (`Last, First`) to the name list Excel file and restart the app.

> **Note**: Close the master Excel file before submitting or deleting. If the file is open in Excel, the save fails with a red **NOT SAVED** message, and nothing is lost from the master file. Close Excel and click Submit again.

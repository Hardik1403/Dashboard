# HR Attrition Excel Dashboard Automation

Automatically adds an interactive, formula-driven HR attrition dashboard inside any Excel (`.xlsx`) employee workbook — leaving your original file and original sheets completely untouched.

## Folder Setup

```text
Auto Dash/
├── input/               ← Drop your original .xlsx files here (never modified)
├── output/              ← Finished workbooks appear here (same filename)
├── make_dashboard.py    ← Main automation script
├── config.yaml          ← Column names, cut-offs, bands, colours, print settings
├── requirements.txt     ← Python packages needed
└── tests/
    └── test_dashboard.py
```

## First-Time Setup (Beginner Steps)

1. **Make sure Python 3.10+ is installed.** Open Command Prompt or PowerShell in this folder and check:
   ```powershell
   python --version
   ```
2. **Install the required packages:**
   ```powershell
   pip install -r requirements.txt
   ```
   *(Note: `xlwings` requires Microsoft Excel installed on Windows/macOS and is only used if an input file already contains charts, images, pivot tables, or macros on its original sheets.)*

## How to Use

### Option 1 — Web Upload UI (Recommended — works with ANY Excel or CSV file!)
Launch the upload interface in your browser:
```powershell
streamlit run app.py
```
1. Drag and drop **any** `.xlsx`, `.xlsm`, or `.csv` file (sales, finance, marketing, inventory, HR, surveys, student grades, etc.).
2. Enter **any dashboard title**, pick a **colour theme**, and choose **Native Excel Slicers** or **Portable Dropdowns**.
3. Click **Generate Excel Dashboard**, then click **Download** (it is also saved to `output/`).

*(If you upload an HR attrition file matching the 10 expected columns, the UI automatically lets you pick between the specialized **HR Attrition Dashboard** and the **Universal Auto-Dashboard**!)*

### Option 2 — Command line (HR Attrition batch mode)
1. Copy your `.xlsx` file into the `input` folder.
2. Run:
   ```powershell
   python make_dashboard.py
   ```
3. Open the finished workbook in the `output` folder (same file name). It opens straight to the new **Dashboard** tab with all your original sheets preserved behind `Dashboard`, `Dash_Calc`, and `Dash_Data`.

### Option 3 — Watch mode (automatic)
Keep the tool running in a terminal so every new `.xlsx` dropped into `input` is processed automatically:
```powershell
python make_dashboard.py --watch
```
- Waits until a file finishes copying before reading it.
- Automatically ignores temporary Excel lock files starting with `~$`.
- Press `Ctrl + C` to stop watching.

## Filter Modes (Slicers vs Dropdowns)

- **Default — Native Clickable Slicers** (`filter_mode: slicers` in `config.yaml`):
  Adds 4 clickable Excel slicers (**Department**, **Salary**, **Years at Company**, and **Repeated Rows**: `Unique` / `Repeat`) connected to the `EmployeeData` table on `Dash_Data`. Every KPI card, subtitle, chart, and table updates live when you click any button (click the funnel icon on a slicer header to clear it). Requires Microsoft Excel installed when generating.
- **Portable Dropdown Mode** (`python make_dashboard.py --dropdowns` or `filter_mode: dropdowns` in `config.yaml`):
  Uses data-validation dropdown cells instead of slicers so it can be generated with `openpyxl` alone and works in LibreOffice and Google Sheets too.

## What Gets Added

- **`Dashboard`** *(first tab, active by default, gridlines hidden)*:
  - Hero title banner with dynamic formula sentence (`"X of Y employees left (Z%)"`)
  - Four live **Slicers** (or dropdowns with `--dropdowns`): **Department**, **Salary**, **Years at company**, and **Repeated rows**
  - Four headline KPI cards with colour-coded accent stripes: Attrition rate, Employees who left, Avg satisfaction (leavers vs stayers), Avg monthly hours (leavers vs stayers)
  - **Why they leave**: native column charts by projects, monthly hours bands, satisfaction bands, and years at company
  - **Types of leavers**: scatter chart of satisfaction vs evaluation (all leavers, unfiltered — noted in title) plus a live filter-reactive summary table
  - **Where they leave**: horizontal bar chart by department (dynamically sorted highest first), plus column charts by salary and promotion
  - Data-quality note showing repeated rows and attrition rate with vs without them
- **`Dash_Calc`**: classic `COUNTIFS` / `AVERAGEIFS` / `INDEX` / `MATCH` / `LARGE` formulas (no Microsoft 365 functions, no macros)
- **`Dash_Data`**: cleaned copy of your employee rows (Excel Table `EmployeeData` in slicer mode) plus `repeated` (`1` = exact duplicate of an earlier row), `repeated_label` (`Unique` / `Repeat`), `leaver_type` (from `config.yaml` cut-offs), and `visible` (`=SUBTOTAL(103, A2)`)

## Customizing (`config.yaml`)

You can adjust everything without editing Python code:
- **`header_aliases`**: add alternative column names (matching ignores case, spaces, and underscores).
- **`leaver_types`**: change the project, satisfaction, or evaluation cut-offs (rules run in order).
- **`hours_bands` / `satisfaction_bands`**: adjust chart band boundaries.
- **`theme`**: update the main colour or scatter-chart colours.
- **`print`**: change paper size or page scaling.

## Data Safety

- Files inside `input/` are never edited or overwritten.
- Before using `openpyxl`, the script checks the workbook XML for existing charts, images/drawings, pivot tables, or macros on your original sheets. If any exist, it switches to `xlwings` with installed Excel so nothing is lost. If Excel/`xlwings` is unavailable, it stops and lists what would be lost.
- Re-running the tool on an already-processed workbook replaces **only** `Dashboard`, `Dash_Calc`, and `Dash_Data`.

## Running the Tests

```powershell
python -m unittest discover -s tests -v
```
If you place your `"Why are employees leaving.xlsx"` workbook in `input/`, the test suite will also verify the exact benchmark metrics from your file automatically.

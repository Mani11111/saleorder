# Door Manufacturing Automation

React + FastAPI starter application for job-order creation, door schedules, configurable calculations, hardware mapping, Excel/PDF generation, validation and job history.

## Important manufacturing note
The uploaded workbook at `templates/uploaded_job_order_reference.xlsx` is the layout and formula reference. The editor and generated files follow the Doorwin section order: job references, grouped door-size schedule, HARDWARE OUR SCOPE with right-side technical specifications, and SUB : POWDER COATING WORK SHEET. The output is a clean recreation of the structure, not a pixel-identical copy of every original workbook cell, logo, and page break.

Initial calculation defaults were taken from formulas visible in the supplied workbook:
- Single leaf shutter width = door width - 82 mm
- Shutter height = door height - 50 mm
- Blank width = shutter width + 139 mm
- Frame width = rebate + 127 mm
- Powder coating dimensions use +45 mm width and +37 mm height

These are provisional starter rules. Have your production engineer confirm every rule, especially double-leaf, unequal-leaf, fire-rated, frame, coating and hardware rules, before production use. The current double-leaf calculations are a configurable first approximation, not certified manufacturing specifications.

## Requirements
- Windows 10/11
- Python 3.11 recommended
- Node.js 20+ recommended
- VS Code

## 1. Start backend (PowerShell)
Open a terminal in the project folder:

```powershell
cd backend
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
uvicorn app.main:app --reload
```

If PowerShell blocks activation, run this in the current terminal:
```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\.venv\Scripts\Activate.ps1
```
Or skip activation and use:
```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m uvicorn app.main:app --reload
```
Backend API: http://127.0.0.1:8000
API docs: http://127.0.0.1:8000/docs

## 2. Start frontend
Open a second VS Code terminal:
```powershell
cd frontend
npm install
npm run dev
```
Open the local URL shown by Vite, usually http://localhost:5173.

## 3. First use
1. Create a job number and client name.
2. Add door rows and choose door classification.
3. Enter width, height, rebate, opening and quantity in mm.
4. Edit the hardware descriptions, quantities/material values, technical specifications, reference fields and powder-coating colour.
5. Click **Preview Doorwin format** and review the complete layout.
6. Click **Download Excel + A4 PDF** once. It saves the latest changes and downloads one ZIP containing both output files.
7. Use Job History to reopen a saved order.
8. Open Calculation Settings to adjust rules and hardware lists.

## Input upload
Upload currently extracts PDF text or Excel cell data for review. It does not yet auto-map every customer document's columns into the door schedule. Review extracted values and enter/verify them in the schedule.

## Data
- SQLite database: `door_jobs.db` (created automatically in project root)
- Calculation rules: `backend/calculation_rules.json`
- Hardware mapping: `backend/hardware_library.json`
- Generated files: `output/`
- Reference workbook: `templates/uploaded_job_order_reference.xlsx`

## Production-readiness work still required
- Confirm all manufacturing formulas with approved company standards.
- Implement robust customer-specific PDF/Excel field mapping and OCR for scanned PDFs (Tesseract installation/configuration is not included in this starter).
- Confirm double-leaf and unequal-leaf calculation branches against their approved Doorwin examples; the single-leaf formulas are matched to the supplied workbook reference.
- Expand hardware BOM quantities and material take-off rules.
- Add authentication, roles, audit log, backups and deployment security before multi-user/company use.


## Doorwin hardware schedule format update

The hardware schedule now follows the supplied Doorwin layout:

- Section title: **HARDWARE OUR SCOPE**
- Left block: serial number, item description, and quantity / material value.
- Right block: technical specifications (for example shutter thickness, sheet thickness, rebate note, and lipping).
- Hardware records are selected from the category of the job's doors (`single_leaf`, `double_leaf_equal`, `double_leaf_unequal`, `fire_rated`).
- Numeric countable items use `quantity`; text material entries use `value` (for example `Honey comb`, `Puff`, `Protective Tape`); right-side notes use `specification`.
- Edit the category schedules in **Calculation Settings → Hardware schedule by door category**. The editor accepts JSON arrays; each item must include a `description`.
- The supplied fire-rated schedule is preloaded with the sample Doorwin entries and quantities. The other categories preserve the existing library item names; confirm their quantities/specifications with your approved production schedule before use.

Both the Excel Job Order sheet and generated A4 PDF now render this hardware block. Excel uses the Doorwin 23-column grid with item description in B:N, quantity/value in O, and technical note in Q:W. The PDF renders the same left/right schedule arrangement.


### Automatic hinge quantity rule

The hardware schedule calculates SS butt hinges from each door height: up to and including 2300 mm, 3 hinges per single-leaf door and 6 hinges per double-leaf door; above 2300 mm, 4 hinges per single-leaf door and 8 hinges per double-leaf door. Door quantity is included in the total. These values are editable under Calculation Settings → hinges.


## Doorwin exact-layout editor, preview and one-click download

The job editor now includes the Doorwin reference fields (ERP, PO, quotation, person), job/door description, editable hardware rows and technical specifications, and powder-coating colour. Click **Preview Doorwin format** to render the complete job-order layout before export. Edit the fields above and preview again to refresh it.

There is one export button: **Download Excel + A4 PDF**. It saves the latest job, generates the Excel and A4 landscape PDF, and downloads both together in one ZIP file. The Excel Job Order sheet places the door schedule, HARDWARE OUR SCOPE, and POWDER COATING WORK SHEET one after another on the same worksheet. The PDF contains the same sections and repeats the company/job/client header and page number on each page.

### Doorwin single-leaf reference formulas

For the supplied 1190 x 2100 mm single-leaf sample, the current preview/generators reproduce these values from the uploaded workbook formulas:
- Shutter: width = door width - 82; length = door height - 50.
- Blank (P): width = shutter width + 139; length = shutter length.
- Blank (L): width = Blank (P) width - 111; length = shutter length.
- Frame cutting: width = rebate + 127 + 29; length = door height + 20; quantity = door quantity x 2.
- Head frame: width = frame cutting width; length = door width + 40; quantity = door quantity.
- Powder coating: shutter = door width + 45 by door height + 37; frame = rebate + 127 by door height; head frame = frame width by door width - 76.
- Powder coating areas use the workbook's A/B/C multipliers (10.754 conversion factor) and multiply by door quantity.

These are the single-leaf formulas visible in the supplied company workbook. Double-leaf and unequal-leaf formula branches must be checked against their corresponding approved template examples before using those outputs for production. The hinge rule remains: up to 2300 mm, 3 hinges per single leaf and 6 per double door; above 2300 mm, 4 and 8 respectively.

## Import an existing Doorwin PDF or Excel job order

1. Start FastAPI and the React frontend using the commands above.
2. In **Job Order**, choose **Upload PDF / Excel**.
3. The importer reads the first Doorwin job-order section and fills the editable job fields, door rows, and any identifiable hardware rows.
4. Review and correct client/job references, every door dimension, quantities, hardware specifications, and powder-coating colour. Imported values are not treated as production-approved until checked.
5. Select **Preview Doorwin format** to review the complete Doorwin layout.
6. Select **Download Excel + A4 PDF** once to download the generated Excel and PDF together in one ZIP.

Supported source formats: text-based PDF, `.xlsx`, and `.xlsm`. Scanned/image-only PDFs need OCR and are not automatically read by this version; the importer displays a warning if it cannot identify door rows. The Excel importer reads the first job order in a worksheet; if a workbook contains multiple job orders, upload/export each job separately. The importer does not use source powder-coating values as trusted calculations: the app recalculates them from its configured manufacturing rules.
#   s a l e o r d e r  
 
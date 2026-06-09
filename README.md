# Tool Launch Mobile App - GitHub Pages Ready

Upload the extracted files/folders at this level to the root of the GitHub repository. Do not upload the ZIP itself.

The required root files are:

1. index.html
2. styles.css
3. data.js
4. app.js
5. manifest.webmanifest
6. service-worker.js
7. README.md
8. icons/ folder

Quick check before uploading: `index.html` should begin with `<!doctype html>`. `data.js` should begin with `window.WORKBOOK_SCHEMA =`.

---

# Tool Launch Mobile App

Generated from: `Tool_Launch_Workbook_Rev.11_2026.05.28.dea.xlsx`

## What this is
This is a phone-friendly Progressive Web App (PWA) for completing the major sections of the Tool Launch Workbook without opening Excel on a laptop.

## How to use
1. Put this folder on an internal web server, SharePoint static file location, or any simple HTTPS host.
2. Open `index.html` on a phone.
3. Use the browser menu to **Add to Home Screen** / **Install App**.
4. After first load, the app caches itself for offline use.
5. Data auto-saves on the phone. Use **Export** to download a JSON backup, Excel-friendly CSV, or printable report.

## Included workbook sections
- SP/program information
- Tool Sampling Checklist with T1/T2/T3/T4 statuses and notes
- Material Record
- Machine Calibration
- Check Ring Test
- Hot Runner Pressure Loss Study
- Cavity Balance Study
- Pack Pressure & Weight Study
- Gate Seal Study
- Color Change Evaluation
- Tolerance Study
- Barrel Capacity Study
- Weight Study
- Net/Gross Weight Calculation
- Image/document capture for end-of-fill, setup sheets, water diagrams, and thermal reports

## Important notes
- This first version does not write directly back into the original Excel workbook on the phone.
- Use the JSON backup as the full data record. Use the CSV/report for easy review by email.
- Photos are compressed before storage, but users should still export reports/backups before clearing browser data.

## Revision 3 updates
- Dropdown selections now advance to the next visible data-entry field instead of staying on the current field.
- Pressing Enter in a single-line input also advances to the next field.
- The HTML report export has been redesigned as a management/customer-friendly report with executive summary cards, status by sample, category summary, open exceptions, study results, notes, and photos.
- The OK vs. NOK KPI is controlled by `REPORT_INCLUDE_OK_NOK_KPI` in `app.js`; set it to `false` to remove the KPI block without rebuilding the app.

## Revision 4 updates
- Checklist status navigation changed: choosing OK, NA, or NP moves to the same T-sample field on the next checklist topic; choosing NOK moves directly to that item's notes field.
- The executive/customer report now includes complete checklist detail plus detailed worksheet data for the supporting studies, calculations, notes, and documentation.
- Report, CSV, JSON, and print/PDF title file names use the SP# when entered.
- Added an in-app report preview with a **Back to form** button so the report can be reviewed without closing the app.
- Added a clear/reset workflow with an export prompt and two separate confirmations before data is erased.

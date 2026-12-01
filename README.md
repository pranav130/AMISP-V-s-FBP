# AMISP Feeder Mapping Dashboard (UPPCL)

Static dashboard (GitHub Pages ready): `index.html` + `data.js`. No server or build tools needed.

## Files
- `index.html` – the dashboard page.
- `chart.umd.js` – Chart.js 4.4.1, kept in the repo so the chart works without an outside CDN.
- `data.js` – all figures, generated from the comparison workbook (Mapping, Sheet1/summary sheet, AMISP feeder master).
- `build_dashboard_data.py` – regenerates `data.js` from the workbook.

## Monthly update
1. Update the workbook (`update_amisp_master.py`, new FBP Data, Mapping, dated status sheet); the Sheet1 pivot refreshes when the workbook opens.
2. Regenerate the data (put the summary sheet date as `--asof`):
   ```
   python build_dashboard_data.py "C:\Users\HP\Desktop\AMISP -SHEET-Updation\comparison OTHER THAN KESCO_Nov.xlsx" --asof 24.11.2026
   ```
   (It picks the sheet named like `dd.mm.yyyy` as the status report; use `--summary-sheet` to name it explicitly.)
3. Commit and push `index.html`, `data.js` and `chart.umd.js`:
   ```
   git add index.html data.js chart.umd.js
   git commit -m "AMISP dashboard data 24.11.2026"
   git push
   ```
4. GitHub → repo Settings → Pages → Deploy from branch `main`, folder `/ (root)` (first time only).

Requires: `pip install pandas openpyxl`

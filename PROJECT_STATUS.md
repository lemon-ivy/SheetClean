# SheetClean project status

## Current status · 2026-12-15

The latest committed application is V0.6 (`87d3e23`).

### Local verification

- Installed the three pinned dependencies from `requirements.txt` in a fresh Windows virtual environment with Python 3.14.10. `pip check` found no broken requirements. All 14 tests passed in 8.535 seconds, including the two-file, 120,000-row export test.
- Ran `Start SheetClean.cmd` in headless mode. The home page and health endpoint returned HTTP 200 on 127.0.0.1:8501. Browser auto-opening and interactive downloads were not retested.

## V0.6 · Batch summary and full CSV export

- Each completed batch shows total, successful and failed counts and each input file's status. Changing files or cleaning settings clears the batch results.
- Each successful input has a full cleaned CSV download. The ZIP includes the same CSV bytes alongside the workbook and JSON report. All three exports share the existing case-insensitive filename numbering.
- The preview table download still uses up to 100 rows. The full CSV uses UTF-8 with BOM and LF record endings. Excel and WPS may infer types when opening CSV files. The workbook export stores text cells explicitly.

### V0.6 verification

- M2 passed 12 tests (11 baseline tests plus batch summary), covering all-success, partial-success and all-failure batches.
- M3 and regression verification passed 14 tests (11 baseline and 3 additional). Coverage includes distinct downloads for colliding names, mixed CSV/XLSX and empty inputs, settings invalidation, embedded quotes and line breaks, leading zeros, literal formula-like text and byte-identical individual and ZIP CSV downloads.
- Two synthetic 60,000-row CSVs were processed together. All 120,000 exported data rows were checked in order. The four preview tables each contained 100 data rows.

### V0.6 acceptance on Windows (2026-11-19)

- All 14 tests passed again in the existing project environment, including the two-file, 120,000-row export check.
- The previous desktop acceptance run confirmed the preview CSV download in Edge and opening the exports in Excel. The preview CSV download failed in the built-in browser. Track this as a browser compatibility observation.
- WPS Office 12.1.0.29690 opened a full CSV and an XLSX from the same SheetClean run read-only via the WPS Spreadsheets desktop automation interface. The CSV records and XLSX text values also matched the synthetic source before opening. No LibreOffice installation was found in the checked Windows installation records or Start menu.

| Sample value | WPS opening the full CSV | WPS opening the XLSX |
| --- | --- | --- |
| `001` | Text, displayed as `001` | Text, displayed as `001` |
| `=1+1` | Interpreted as a formula, displayed as `2` | Literal text `=1+1` |
| `中文` | Preserved | Preserved |
| `他说"你好", OK` | Both quotes and the comma stayed in one cell | Same |
| `first` and `last` separated by LF | Line break stayed in one cell | Same |

Both sheets contained three rows and six columns. Markers to the right of the multiline field and on the next row stayed in place. Use XLSX when formula-like text must remain literal on opening.

**Acceptance decision.** Batch Summary and Full CSV Export passed within the documented CSV type-inference limits. The built-in browser preview download remains under observation. V0.6 was committed as `87d3e23` after the V0.5 baseline `3ac9d6f`.

## V0.5 · Windows local release

Implementation and automated verification complete. See the subsequent V0.6 acceptance notes above.

- Double-click **Start SheetClean.cmd** to launch using the existing project environment. The first-time Windows setup is in **README.md**.
- The English workflow guides users through file selection, cleaning options, progress, and downloads. Results distinguish complete success, partial success, and complete failure.
- Each successful file has a before/after preview of up to 100 rows per view. Excel, JSON, and ZIP downloads still contain the full results.
- The standard launcher and project configuration bind Streamlit to 127.0.0.1 and disable its usage statistics. The application processes files locally and has no external upload integration.
- V0.4 cleaning rules, export behavior, and upload limits remain in place. Source data and historical outputs were preserved.

### Historical verification

- V0.4 baseline: 9 of 9 tests passed before the update.
- V0.5: 11 of 11 tests passed from the original project directory, covering cleanup, limits, file isolation, previews, exports, and invalidation when settings change.
- The Windows launcher started Streamlit in headless test mode. The loopback health endpoint and app page responded successfully.
- Tested with Python 3.14.10 in the existing Windows environment. Fresh installation on another PC and visible browser auto-opening were not tested.

## Manual acceptance checklist

1. Double-click **Start SheetClean.cmd** and confirm the browser opens, or use the local address printed in the window.
2. Upload `example.csv` from the README, clean it, and confirm the before/after preview shows 3 and 2 data rows.
3. Click the full CSV, Excel, JSON, and ZIP downloads in the browser. In Excel or WPS, confirm that IDs such as `001` still have leading zeros.

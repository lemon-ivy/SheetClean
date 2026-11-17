# SheetClean project status

## V0.5 · Windows local release

Implementation and automated verification complete. Browser acceptance on the user's desktop is pending.

- Double-click **Start SheetClean.cmd** to launch using the existing project environment. The first-time Windows setup is in **README.md**.
- The English workflow guides users through file selection, cleaning options, progress, and downloads. Results distinguish complete success, partial success, and complete failure.
- Each successful file has a before/after preview of up to 100 rows per view. Excel, JSON, and ZIP downloads still contain the full results.
- The standard launcher and project configuration bind Streamlit to 127.0.0.1 and disable its usage statistics. The application processes files locally and has no external upload integration.
- V0.4 cleaning rules, export behavior, and upload limits remain in place. Source data and historical outputs were preserved.

## Verification

- V0.4 baseline: 9 of 9 tests passed before the update.
- V0.5: 11 of 11 tests passed from the original project directory, covering cleanup, limits, file isolation, previews, exports, and invalidation when settings change.
- The Windows launcher started Streamlit in headless test mode. The loopback health endpoint and app page responded successfully.
- Tested with Python 3.14.10 in the existing Windows environment. Fresh installation on another PC and visible browser auto-opening were not tested.

## Manual acceptance

1. Double-click **Start SheetClean.cmd** and confirm the browser opens, or use the local address printed in the window.
2. Upload the included `customers.csv`, clean it, and confirm the before/after preview shows 6 and 4 rows.
3. Click the Excel, JSON, and ZIP downloads in the browser. In Excel or WPS, confirm that IDs such as `001` still have leading zeros.

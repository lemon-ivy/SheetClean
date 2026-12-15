# SheetClean V0.6

SheetClean cleans CSV and Excel workbooks on your Windows computer. It can trim spaces from headers and cells, remove identical rows, and export the results with a report. Your source files stay unchanged.

New here? Start with [Windows setup](#windows-setup). See [Project status](PROJECT_STATUS.md) for test coverage and known limitations.

## Start SheetClean

Double-click **Start SheetClean.cmd**. If your browser does not open, visit [http://127.0.0.1:8501](http://127.0.0.1:8501) or use the address shown in the SheetClean window. Leave that window open while using the app. Press **Ctrl+C** in the window to stop it.

## Windows setup

If SheetClean is already set up on your computer, you can start it immediately. For a new installation:

1. Install Python 3.14 for Windows with the Python launcher available.
2. Extract the project files into a folder you can write to. Open PowerShell in that folder.
3. Run these commands once. The dependency installation normally requires internet access.

   ```powershell
   py -3.14 -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   ```

4. Double-click **Start SheetClean.cmd**.

If `py` is unavailable or cannot find Python 3.14, use `python -m venv .venv` after confirming that `python --version` reports Python 3.14. If port 8501 is busy, close the other local server or launch from PowerShell with a different port:

```powershell
$env:STREAMLIT_SERVER_PORT = '8502'
& '.\Start SheetClean.cmd'
```

## Clean and download files

1. Drag one or more **.csv** or **.xlsx** files into the upload area, or browse for them. Use the [example below](#try-a-small-example) if you need a test file.
2. Choose whether to trim leading and trailing spaces and remove identical rows. When both options are on, trimming happens first.
3. Select **Clean files**. The batch summary shows the total, successful and failed file counts and lists each file's status. Any errors include the filename and reason.
4. Open **Preview before and after** to compare up to 100 data rows. Each table's download control exports just that preview.
5. Select **Download full CSV (.csv)** for all cleaned rows. Each successful file also has an Excel workbook and JSON row-count report. **Download all results (ZIP)** includes all three files for each successful input.

The full CSV uses UTF-8 with a byte order mark, commas and LF record endings. Fields are quoted to preserve commas, quotes and embedded line breaks. Values such as `001` and `=1+1` are written as text exactly as they appear after cleaning. Excel or WPS may interpret those values as numbers or formulas when opening a CSV. For text-sensitive data, use the Excel download or import the CSV with those columns set to text.

XLSX processing reads the first worksheet and exports a new workbook. CSV files should be comma-separated and use UTF-8 or GB18030. Files may be up to 16 MiB each. Successful files in one batch may total up to 32 MiB and 1,100,000 cells, including headers. Each XLSX may expand to up to 64 MiB.

## Try a small example

Save this as `example.csv` in UTF-8. With both cleaning options enabled, the space before Ada is removed and the two rows with ID `001` become identical. The result has two data rows.

```csv
id,name
001, Ada
001,Ada
002,Lin
```

For a single file you can also run the command-line tool from the project folder:

```powershell
.\.venv\Scripts\python.exe sheetclean.py .\example.csv
```

The command applies both cleaning steps and writes `example_cleaned.xlsx` and `example_report.json` to `sheetclean_output` beside the input. It stops if either output already exists. The batch limits above apply to the web app. Use trusted files and avoid opening untrusted CSV exports directly in spreadsheet software.

## Local processing and privacy

The standard launcher binds the app to your computer's loopback address and disables Streamlit usage statistics. The browser sends selected files to the SheetClean process on the same computer. SheetClean has no external upload integration. The web app keeps results in its local session and writes copies when you download them through your browser. After setup, the cleaning workflow can run offline.

## Run the tests

From PowerShell in the project folder:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

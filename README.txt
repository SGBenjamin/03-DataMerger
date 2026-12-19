SPREADSHEET MERGER & JOINER
==========================

App folder:
C:\pythoncourse\apps\03-DataMerger

Follow these steps in order:

1. Before installing or running anything, open Command Prompt and type this one word:
   activate
   Check that (venv_py312) appears at the start of the line before continuing.
   The activate command works from any folder. Keep venv_py312 outside the app folder.

2. Open this folder in VS Code:
   C:\pythoncourse\apps\03-DataMerger
   You should see app.py, requirements.txt, and README.txt.

3. In Command Prompt, go to the app folder:
   cd /d C:\pythoncourse\apps\03-DataMerger

4. Install the required packages inside the active venv_py312:
   python -m pip install -r requirements.txt

5. Start the app from the app folder:
   python -m streamlit run app.py

6. Open the local web address shown in Command Prompt in your browser.

Using the app
-------------
- Upload File 1 and File 2 as Excel (.xlsx) or CSV files.
- Choose Match side-by-side to select matching columns and decide which File 1 rows to keep.
- Choose Stack rows (Append) to put both files' rows into one table.
- Select Merge Files to view the result, then select Download Merged Excel to save merged_output.xlsx.

Package versions
----------------
The app uses Streamlit 1.68.0, pandas 3.1.2, and openpyxl 3.1.5.

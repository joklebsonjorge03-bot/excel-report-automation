# Excel Report Automation
Python script that merges multiple Excel files into one report.

## Live demo
[Try it online](https://excel-report-automation-junte-planilhas.streamlit.app/)

Upload .xlsx files with the columns produto and valor. Please use fictitious data only.

## Screenshot
![Report](relatorio.png)

## The problem
Copying data from several spreadsheets by hand takes time and causes mistakes.

## What it does
- Reads all .xlsx files in the input folder
- Checks for the required columns
- Creates totals by file and by product
- Saves everything in one Excel report

## How to run
```
pip install -r requirements.txt
python criar_exemplos.py
python relatorio.py
```

Each spreadsheet needs the columns: produto, valor.
All sample data is fictitious.
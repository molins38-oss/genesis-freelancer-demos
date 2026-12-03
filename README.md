# Excel reporting and data-cleanup demos

These examples use fictional records. The Excel automation reads a CSV and an XLSX file, normalizes dates, removes an exact duplicate and records import exceptions. The resulting workbook contains a filterable master sheet, a summary with live formulas and chart, and an import log.

| Demo | Open |
| --- | --- |
| Automated Excel report | [Example workbook](demos/excel-report/03_consolidated_report.xlsx) |
| Document proofreading and PDF conversion | [Input, corrected document and PDF](demos/word-proofreading/) |
| Contact form transcription | [Mock forms and filterable workbook](demos/forms-to-excel/) |
| Web directory extraction | [Mock directory extracts, Excel and exceptions](demos/web-to-excel/) |

The three other examples are sample outputs. The directory uses mock pages. The proofreading sample shows fixed example corrections, with a PDF rendered from the corrected DOCX.

## Run the Excel demo

From the repository root with Python 3.13:

~~~sh
python -m pip install -r requirements.txt
python -m unittest -v
python report.py fixtures/orders_a.csv fixtures/orders_b.xlsx --output output/report.xlsx
~~~

The sample reconciles nine input rows to seven orders totaling USD 750.00. The import log records the blank category, exact duplicate and invalid date.

# Company Automation Hub

## Included
- `app.py`: P P chat + Safe Mode Raw Excel audit + Auto_Pivot workflow
- `pivot_refresh.py`: LibreOffice Pivot refresh helper
- `Auto_Pivot_Live_25-Nov_R1_Combined_FIXED.xlsx`: R1/R1S combined template

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

Set Streamlit secrets from `.streamlit_secrets.toml.example` (rename/copy to `.streamlit/secrets.toml`).

## Workflow
1. Upload Raw Excel and run P P audit.
2. Any finding in Missing Data, Car ID Potential Error, Blank Header Findings, or Missing Task No Audit stops the workflow.
3. Only Audit PASS enables Auto_Pivot processing.
4. Download the prepared workbook, then open Daily Report (set `DAILY_REPORT_URL`) and upload the Auto_Pivot workbook plus Report Excel.

The original Raw Excel is never overwritten. The Auto_Pivot step uses the provided combined R1 template. LibreOffice refresh is attempted when available; when it is unavailable, the workbook is still returned with refresh-on-open cache settings.

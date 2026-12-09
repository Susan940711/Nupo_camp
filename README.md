# Nupo Camp EPI report

Builds the PRF-style EPI report from the Nupo Camp workbook using the included report logic.

- Reads only 2026 session sheets (names like `8.1.69`); other sheets are skipped.
- Vaccine/visit date comes from the sheet name; DOB from `ว/ด/ป เกิด` (Buddhist year converted to Gregorian); sex from the title prefix.
- Site labels (Organization, Project Name, etc.) are constants at the top of `Nupo Camp EPI report.py`.

Install dependencies with `python -m pip install -r requirements.txt`, then run:

```
python "Nupo Camp EPI report.py" "Nupo Camp.xlsx" Nupo_Camp_EPI_report.xlsx
streamlit run nupo_app.py
```

Close the workbook in Excel before running.

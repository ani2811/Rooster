# Shift Rooster CSV Generator 

## Run
Requires Python 3.10+.

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
python -m pip install -r requirements.txt
streamlit run app.py
```

## Use
1. Upload an `.xlsx` or `.xlsm` monthly shift rooster.
2. Select the worksheet and the row containing column headings.
3. Map Employee Name, Employee Code and (optionally) the Weekly Off weekday column.
4. Select the month and year.
5. Review or adjust the daily date-column mapping.
6. Check the extracted roster preview.
7. Generate and download one CSV per employee, or all files in a ZIP.

## Supported rooster layout
One employee per row, with a name column, employee code column, optional WO weekday column, and one shift cell per calendar day. Date headings can be `1`, `1-Oct`, `01/10/2026`, etc. Group-heading and blank rows are skipped if they do not contain both a name and employee code.

## Shift conversion
- A -> Jajpur - Plant A Shift
- B -> Jajpur - Plant B Shift
- C -> Jajpur - Plant C Shift
- G or General -> Jajpur - General Shift
- WO, W/O or OFF -> Jajpur - General Shift

Output columns: `Email/Employee ID`, `From Date`, `To Date`, `Shift Name`, `Weekly Off Name`.
From Date and To Date are identical and formatted `DD-MM-YYYY`.
Weekly Off Name is taken from the dedicated WO weekday column if present; otherwise it is derived from the weekdays of WO cells.

## Important
The app validates all daily cells and reports invalid/missing values rather than silently assigning a shift. Verify the preview and errors before using the output operationally.

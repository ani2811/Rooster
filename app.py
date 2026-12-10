import streamlit as st
try:
    import openpyxl
    st.success(f"openpyxl installed: {openpyxl.__version__}")
except Exception as e:
    st.error(f"openpyxl error: {repr(e)}")
import streamlit as st
import pandas as pd
import calendar, re, io, zipfile
from datetime import date, datetime
from pathlib import Path

st.set_page_config(page_title="Shift Rooster Generator", page_icon="📅", layout="wide")
st.title("Shift Schedule → Shift Rooster CSV")
st.write("Upload an Excel shift schedule, review the detected employee shifts, and export one CSV per employee.")

st.info("The app reads Excel cells directly. Review the preview and validation messages before downloading.")

uploaded = st.file_uploader("Upload shift schedule", type=["xlsx", "xlsm"])
if not uploaded:
    st.markdown("#### Expected workbook")
    st.markdown("- One row per employee\n- Columns for employee name and employee code\n- One column per calendar date, with A/B/C/G or WO in each cell\n- Optional WO column containing the employee's weekly-off weekday")
    st.stop()

try:
    book = pd.ExcelFile(uploaded)
except Exception as e:
    st.error(f"Could not open this workbook: {e}")
    st.stop()

sheet = st.selectbox("Worksheet", book.sheet_names)
raw = pd.read_excel(book, sheet_name=sheet, header=None, dtype=object)
if raw.empty:
    st.error("The selected worksheet is empty.")
    st.stop()

st.subheader("1. Identify the header row")
st.caption("Choose the row containing headings such as NAME, EMP ID, WO, 1-Oct, 2-Oct, etc.")
header_row = st.number_input("Header row number (as shown in Excel)", min_value=1, max_value=max(1,len(raw)), value=1, step=1)-1
headers = raw.iloc[int(header_row)].tolist()
def clean_header(x, i):
    if pd.isna(x): return f"Unnamed_{i+1}"
    if isinstance(x, (datetime, date, pd.Timestamp)): return x.strftime("%d-%b")
    return str(x).strip()
cols = [clean_header(x,i) for i,x in enumerate(headers)]
data = raw.iloc[int(header_row)+1:].copy()
data.columns = cols
data = data.reset_index(drop=True)

st.subheader("2. Map employee columns")
left, mid, right = st.columns(3)
with left:
    name_col = st.selectbox("Employee name column", cols, index=next((i for i,c in enumerate(cols) if c.strip().upper() in ["NAME","EMPLOYEE NAME"]),0))
with mid:
    id_col = st.selectbox("Employee code column", cols, index=next((i for i,c in enumerate(cols) if c.strip().upper() in ["EMP ID","EMPLOYEE ID","EMPLOYEE CODE","EMAIL/EMPLOYEE ID","CODE"]), min(1,len(cols)-1)))
with right:
    wo_candidates=[c for c in cols if c.strip().upper() in ["WO","WEEKLY OFF","WEEKLY OFF NAME"]]
    wo_col=st.selectbox("Weekly-off weekday column (optional)", ["— derive from WO cells —"]+wo_candidates)

st.subheader("3. Set roster month")
# Try to infer month/year from workbook title and date-like headers
all_text = " ".join([str(x) for x in headers if not pd.isna(x)]) + " " + str(uploaded.name)
month_names={m.lower():i for i,m in enumerate(calendar.month_name) if m}
month_names.update({m.lower():i for i,m in enumerate(calendar.month_abbr) if m})
detected_month=None
for token, num in month_names.items():
    if re.search(rf"\b{re.escape(token)}\b", all_text, re.I):
        detected_month=num; break
year_match=re.search(r"\b(20\d{2})\b",all_text)
c1,c2=st.columns(2)
with c1:
    month=st.selectbox("Month",range(1,13),index=(detected_month or 10)-1,format_func=lambda m:calendar.month_name[m])
with c2:
    year=st.number_input("Year",min_value=2020,max_value=2099,value=int(year_match.group(1)) if year_match else 2026,step=1)

st.subheader("4. Identify daily shift columns")
st.caption("The app detects headers containing day numbers (for example 1, 1-Oct, 01/10/2026). You can adjust the mapping below.")
days_in_month=calendar.monthrange(int(year),int(month))[1]
def day_from_header(h):
    s=str(h).strip()
    if isinstance(h,(datetime,date,pd.Timestamp)): return h.day
    # Full date-like header
    try:
        dt=pd.to_datetime(s,dayfirst=True,errors="raise")
        if dt.month==int(month): return int(dt.day)
    except: pass
    m=re.match(r"^\s*(\d{1,2})(?:\s*[-/ ]|$)",s)
    if m:
        d=int(m.group(1))
        if 1<=d<=days_in_month: return d
    if s.isdigit() and 1<=int(s)<=days_in_month: return int(s)
    return None

excluded={name_col,id_col}
if wo_col!="— derive from WO cells —": excluded.add(wo_col)
available=[c for c in cols if c not in excluded]
mapping={}
for c in available:
    d=day_from_header(c)
    if d and d not in mapping: mapping[d]=c
with st.expander("Review / adjust date-column mapping",expanded=True):
    mapping_cols=st.columns(4)
    for d in range(1,days_in_month+1):
        opts=["— missing —"]+available
        default=mapping.get(d,"— missing —")
        with mapping_cols[(d-1)%4]:
            chosen=st.selectbox(f"{d} {calendar.month_abbr[int(month)]}",opts,index=opts.index(default),key=f"day_{d}")
            if chosen!="— missing —": mapping[d]=chosen
            elif d in mapping: del mapping[d]

missing=[d for d in range(1,days_in_month+1) if d not in mapping]
if missing:
    st.warning("Missing date columns: "+", ".join(map(str,missing))+". Map these columns before generating.")

st.subheader("5. Review extracted schedule")
preview_cols=[name_col,id_col]+([wo_col] if wo_col!="— derive from WO cells —" else [])+[mapping[d] for d in sorted(mapping)]
preview=data[preview_cols].copy() if preview_cols else data.copy()
st.dataframe(preview, use_container_width=True, hide_index=True)

def norm_shift(v):
    if pd.isna(v): return None
    s=str(v).strip().upper().replace(" ","")
    if s in ["WO","W/O","W-O","OFF","WEEKLYOFF"]: return "WO"
    if s in ["A","B","C"]: return s
    if s in ["G","GENERAL"]: return "G"
    return None

if st.button("Generate individual CSV files", type="primary", disabled=bool(missing)):
    files={}
    problems=[]
    skipped=0
    for ridx,row in data.iterrows():
        name="" if pd.isna(row[name_col]) else str(row[name_col]).strip()
        emp="" if pd.isna(row[id_col]) else str(row[id_col]).strip()
        # Ignore group headings and blank rows
        if not name or not emp:
            if name or emp: problems.append(f"Excel row {int(header_row)+ridx+2}: missing name or employee code (row skipped).")
            skipped+=1
            continue
        shifts=[]
        bad=[]
        for d in range(1,days_in_month+1):
            val=row[mapping[d]]
            code=norm_shift(val)
            if code is None:
                bad.append(f"day {d}: {val!r}")
            shifts.append(code)
        if bad:
            problems.append(f"{name} ({emp}): invalid/missing shift — "+", ".join(bad))
            continue
        wo_days=[d for d,s in enumerate(shifts,1) if s=="WO"]
        if wo_col!="— derive from WO cells —" and not pd.isna(row[wo_col]) and str(row[wo_col]).strip():
            weekly_off=str(row[wo_col]).strip().upper()
            # Expand weekday abbreviations (e.g. THU -> Thursday).
            weekday_names = {
                "MON": "Monday", "MONDAY": "Monday",
                "TUE": "Tuesday", "TUES": "Tuesday", "TUESDAY": "Tuesday",
                "WED": "Wednesday", "WEDS": "Wednesday", "WEDNESDAY": "Wednesday",
                "THU": "Thursday", "THUR": "Thursday", "THURS": "Thursday", "THURSDAY": "Thursday",
                "FRI": "Friday", "FRIDAY": "Friday",
                "SAT": "Saturday", "SATURDAY": "Saturday",
                "SUN": "Sunday", "SUNDAY": "Sunday",
            }
            weekly_off = weekday_names.get(weekly_off, weekly_off.title())
        else:
            weekly_off=", ".join(sorted({date(int(year),int(month),d).strftime("%A") for d in wo_days}))
        out_rows=[]
        for d,code in enumerate(shifts,1):
            shift_name={"A":"Jajpur - Plant A Shift","B":"Jajpur - Plant B Shift","C":"Jajpur - Plant C Shift","G":"Jajpur - General Shift","WO":"Jajpur - General Shift"}[code]
            dt=date(int(year),int(month),d).strftime("%d-%m-%Y")
            out_rows.append([emp,dt,dt,shift_name,weekly_off])
        out=pd.DataFrame(out_rows,columns=["Email/Employee ID","From Date","To Date","Shift Name","Weekly Off Name"])
        safe=re.sub(r"[^A-Za-z0-9 _-]","",name).strip()
        fname=f"{safe} {int(month):02d}.csv"
        files[fname]=out.to_csv(index=False,encoding="utf-8-sig")
    st.session_state["generated_files"]=files
    st.session_state["generation_problems"]=problems
    st.session_state["generation_skipped"]=skipped

if "generated_files" in st.session_state:
    files=st.session_state["generated_files"]
    problems=st.session_state.get("generation_problems",[])
    if files:
        z=io.BytesIO()
        with zipfile.ZipFile(z,"w",zipfile.ZIP_DEFLATED) as archive:
            for fn,content in files.items(): archive.writestr(fn,content)
        st.success(f"Generated {len(files)} employee CSV files.")
        st.download_button("Download all CSV files (ZIP)",z.getvalue(),file_name=f"Shift_CSVs_{calendar.month_name[int(month)]}_{int(year)}.zip",mime="application/zip")
        with st.expander("Individual CSV downloads"):
            for fn,content in files.items():
                st.download_button(f"Download {fn}",content,file_name=fn,mime="text/csv",key="dl_"+fn)
    if problems:
        st.error("Some rows need correction:")
        for p in problems: st.write("• "+p)
    if not files:
        st.error("No CSVs were generated. Correct the errors and try again.")

st.divider()
st.caption("Shift rules: A/B/C map to their respective Jajpur Plant shifts; G/General maps to Jajpur - General Shift; WO also maps to Jajpur - General Shift. The Weekly Off Name is taken from the optional WO column, or derived from the weekdays on which WO appears. Each date is written as both From Date and To Date.")

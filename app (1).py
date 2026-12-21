import base64, calendar, csv, io
from datetime import date
import pandas as pd
import streamlit as st
from groq import Groq
from openpyxl.styles import Font, PatternFill
import pdfplumber
import pypdfium2 as pdfium
from PIL import Image, ImageOps

MODEL = "openai/gpt-oss-120b"
VISION_MODEL = "qwen/qwen3.8-27b"
SHIFTS = {"M": "Morning", "E": "Evening", "N": "Night"}
CODES = {*SHIFTS, "O", "H", "PL", "UL", "AA", "A"}
CLUSTERS = ["Hard", "Harder", "Hardest"]
EMP_COLS = ["Employee ID", "Employee Name", "Job Type", "Grade", "Designation",
            "Posting Office", "Date of Joining", "Cluster", "Basic Salary", "Leave Balance"]

def to_excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = "C2"
            for cell in ws[1]:
                cell.font = Font(name="Arial", bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")
                ws.column_dimensions[cell.column_letter].width = 8 if cell.value.isdigit() else 18
    return buf.getvalue()

def period(year, month):
    end = pd.Timestamp(year, month, 20)
    return pd.date_range(end - pd.DateOffset(months=1) + pd.Timedelta(days=1), end)

def template(dates):
    """Sample workbook with made-up data, including deliberate errors."""
    emp = pd.DataFrame([
        ["E001", "Sample One", "Regular", "17", "Medical Officer", "Office A", "2020-01-15", "Hard", 90000, 10],
        ["E002", "Sample Two", "Contract", "16", "Nurse", "Office B", "2022-03-01", "Harder", 60000, 5],
        ["E003", "Sample Three", "Regular", "5", "Ward Boy", "Office C", "2019-07-10", "Hardest", 40000, 8],
        ["E004", "Sample Four", "Regular", "11", "Technician", "Office A", "2021-05-05", "", 50000, 12],
    ], columns=EMP_COLS)
    days = len(dates)
    rows = []
    for i, emp_id in enumerate(["E001", "E002", "E002"]):  # E002 duplicated, E003 missing
        marks = ["MEN"[i]] * days
        marks[6], marks[13], marks[20] = "O", "O", "O"
        if i == 0:
            marks[2], marks[3], marks[4], marks[8] = "PL", "A", "AA", ""
        rows.append([emp_id] + marks)
    clean = ["M"] * days
    clean[4], clean[5] = "PL", "A"
    rows.append(["E004"] + clean)
    att = pd.DataFrame(rows, columns=["Employee ID"] + [str(d.day) for d in dates])
    return to_excel({"Employees": emp, "Attendance": att})

def read_sheet(book, name):
    df = pd.read_excel(book, sheet_name=name, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    df["Employee ID"] = df["Employee ID"].fillna("").str.strip().str.upper()
    return df

def clean(df):
    df.columns = [str(c or "").strip() for c in df.columns]
    df = df.rename(columns={c: "Employee ID" for c in df.columns if c.lower().replace("_", " ") == "employee id"})
    if "Employee ID" not in df.columns:
        raise ValueError("No 'Employee ID' column found")
    df["Employee ID"] = df["Employee ID"].fillna("").astype(str).str.strip().str.upper()
    return df[df["Employee ID"] != "EMPLOYEE ID"]  # drops repeated page headers

@st.cache_data(show_spinner="AI is reading the page...")
def read_image(data, day_list):
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")
    img.thumbnail((2000, 2000))
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=85)
    url = "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()
    header = ["Employee ID"] + list(day_list)
    prompt = ("Copy this muster roll as CSV only, no other text. Header: " + ",".join(header) +
              ". One line per employee row. Copy codes exactly. Use ? if unclear and leave empty cells empty. Never guess.")
    client = Groq(api_key=st.secrets["GROQ_API_KEY"], max_retries=5)
    reply = client.chat.completions.create(
        model=VISION_MODEL, temperature=0, max_completion_tokens=4500, reasoning_effort="none",
        messages=[{"role": "user", "content": [{"type": "text", "text": prompt},
                  {"type": "image_url", "image_url": {"url": url}}]}])
    if reply.choices[0].finish_reason == "length":
        raise ValueError("Page has too many rows. Upload it as two smaller photos.")
    lines = [r for r in csv.reader(reply.choices[0].message.content.strip().splitlines())
             if len(r) > 1 and r[0].strip().lower() != "employee id"]
    # A row with the wrong number of cells may be shifted, so mark every day unclear
    rows = [r if len(r) == len(header) else [r[0]] + ["?"] * len(day_list) for r in lines]
    return pd.DataFrame(rows, columns=header)

def read_attendance(file, day_list):
    """Returns (table, was_read_by_ai)."""
    name, data = file.name.lower(), file.getvalue()
    if name.endswith(".xlsx"):
        book = pd.ExcelFile(io.BytesIO(data))
        sheet = "Attendance" if "Attendance" in book.sheet_names else 0
        return clean(pd.read_excel(book, sheet_name=sheet, dtype=str).dropna(how="all")), False
    if not name.endswith(".pdf"):
        return clean(read_image(data, day_list)), True
    tables, used_ai = [], False
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for number, page in enumerate(pdf.pages):
            table = page.extract_table()
            try:
                tables.append(clean(pd.DataFrame(table[1:], columns=table[0])))
            except (TypeError, ValueError, IndexError):  # scanned page
                buf = io.BytesIO()
                pdfium.PdfDocument(data)[number].render(scale=2).to_pil().save(buf, "PNG")
                tables.append(clean(read_image(buf.getvalue(), day_list)))
                used_ai = True
    return pd.concat(tables, ignore_index=True), used_ai

def process(emp, att, year, month, deduct_aa):
    dates = period(year, month)
    days = len(dates)
    report, errors = [], []
    def log(emp_id, issue):
        errors.append({"Employee ID": emp_id, "Issue": issue})

    for emp_id in att.loc[~att["Employee ID"].isin(emp["Employee ID"]), "Employee ID"]:
        log(emp_id, "In attendance but not in employee database")
    dup_emp = set(emp.loc[emp["Employee ID"].duplicated(), "Employee ID"])

    for _, e in emp.drop_duplicates("Employee ID").iterrows():
        emp_id, remarks, hold = e["Employee ID"], [], False
        rows = att[att["Employee ID"] == emp_id]
        joined = pd.to_datetime(e["Date of Joining"], errors="coerce")
        basic = pd.to_numeric(e["Basic Salary"], errors="coerce")
        balance = pd.to_numeric(e["Leave Balance"], errors="coerce")

        if emp_id in dup_emp:
            remarks.append("Duplicate in employee database"); hold = True
        if len(rows) == 0:
            remarks.append("Attendance record missing"); hold = True
        if len(rows) > 1:
            remarks.append("Duplicate attendance rows"); hold = True
        if pd.isna(basic) or basic <= 0:
            remarks.append("Invalid basic salary"); hold, basic = True, 0
        if pd.isna(joined):
            remarks.append("Invalid joining date"); hold = True
        if pd.isna(balance):
            remarks.append("Leave balance missing"); hold, balance = True, 0

        count = {c: 0 for c in CODES}
        not_joined, bad = 0, []
        for date_ in dates:
            d = date_.day
            if pd.notna(joined) and date_ < joined:
                not_joined += 1
                continue
            if len(rows) == 0:
                continue
            value = rows.iloc[0].get(str(d))
            code = "" if pd.isna(value) else str(value).strip().upper()
            if code in CODES:
                count[code] += 1
            else:
                bad.append(str(d))
        if bad:
            remarks.append("Blank/invalid on day " + ", ".join(bad)); hold = True
        if count["PL"] > balance:
            remarks.append("Paid leave exceeds balance, HR to check"); hold = True

        present = sum(count[s] for s in SHIFTS)
        unpaid = count["UL"] + count["A"] + (count["AA"] if deduct_aa else 0)
        deduction = round(basic / days * (unpaid + not_joined), 2)
        for r in remarks:
            log(emp_id, r)

        row = {k: e[k] for k in EMP_COLS[:6]}
        row["Date of Joining"] = "" if pd.isna(joined) else joined.strftime("%d-%m-%Y")
        row.update({name: count[code] for code, name in SHIFTS.items()})
        cluster = str(e["Cluster"]).strip().title()
        row["Cluster"] = cluster if cluster in CLUSTERS else ""
        row.update({f"{c} Days": present if cluster == c else 0 for c in CLUSTERS})
        row.update({
            "Total Present Days": present, "Paid Leave": count["PL"],
            "Authorized Absence": count["AA"], "Unpaid Leave": count["UL"],
            "Absent": count["A"], "Leave Balance": balance - count["PL"],
            "Basic Salary": basic,
            "Deduction": None if hold else deduction,
            "Net Salary": None if hold else round(basic - deduction, 2),
            "Status": "HOLD" if hold else "Ready for approval",
            "HR Approval": "",
            "Remarks": "; ".join(remarks),
        })
        report.append(row)
    return pd.DataFrame(report), pd.DataFrame(errors, columns=["Employee ID", "Issue"])

def ai_summary(stats):
    client = Groq(api_key=st.secrets["GROQ_API_KEY"])
    reply = client.chat.completions.create(model=MODEL, messages=[{
        "role": "user",
        "content": f"Write a short payroll summary for HR approval. Use only these figures: {stats}"}])
    return reply.choices[0].message.content

st.set_page_config(page_title="Easy HR Payroll", layout="wide")
st.title("Easy HR Payroll")

today = date.today()
cycle = pd.Timestamp(today) - pd.DateOffset(months=0 if today.day > 20 else 1)
year = st.sidebar.number_input("Year (cycle end)", 2020, 2100, cycle.year)
month = st.sidebar.selectbox("Month (cycle end)", range(1, 13), cycle.month - 1,
                             format_func=lambda m: calendar.month_name[m])
deduct_aa = st.sidebar.checkbox("Deduct authorized absence", value=False)
dates = period(year, month)
day_list = tuple(str(d.day) for d in dates)
st.info(f"Attendance cycle: {dates[0]:%d %b %Y} to {dates[-1]:%d %b %Y}")

st.download_button("Download sample Excel template", template(dates), "payroll_template.xlsx")
st.caption("Codes: M, E, N = shifts | O = weekly off | H = holiday | PL = paid leave | "
           "UL = unpaid leave | AA = authorized absence | A = absent")
emp_file = st.file_uploader("1. Employee database (Excel, sheet 'Employees')", type="xlsx")
files = st.file_uploader("2. Muster roll (PDF, JPG or Excel)", type=["pdf", "jpg", "jpeg", "png", "xlsx"],
                         accept_multiple_files=True)
if not emp_file or not files:
    st.stop()

try:
    emp = clean(pd.read_excel(emp_file, sheet_name="Employees", dtype=str).dropna(how="all"))
    missing = [c for c in EMP_COLS if c not in emp.columns]
    if missing:
        st.error("Missing employee columns: " + ", ".join(missing))
        st.stop()
    results = [read_attendance(f, day_list) for f in files]
except Exception as ex:
    st.error(f"Could not read a file: {ex}")
    st.stop()

att = pd.concat([table for table, _ in results], ignore_index=True)
att = att.reindex(columns=["Employee ID", *day_list])
file_key = "-".join(f.file_id for f in files) + f"-{year}-{month}"
st.subheader("Check and correct attendance")
att = st.data_editor(att, num_rows="dynamic", hide_index=True, key=file_key)
att["Employee ID"] = att["Employee ID"].fillna("").astype(str).str.strip().str.upper()
if any(ai for _, ai in results):
    if not st.checkbox("I checked the AI-read attendance against the original", key="ok" + file_key):
        st.stop()
report, errors = process(emp, att, year, month, deduct_aa)

if report.empty:
    st.warning("No employees found.")
    st.stop()

stats = {
    "Month": f"{dates[0]:%d %b} to {dates[-1]:%d %b %Y}",
    "Employees": len(report),
    "On hold": int((report["Status"] == "HOLD").sum()),
    "Total deductions": round(float(report["Deduction"].sum()), 2),
    "Total net salary (ready only)": round(float(report["Net Salary"].sum()), 2),
    "Errors found": len(errors),
}
for col, key in zip(st.columns(5), list(stats)[1:]):
    col.metric(key, f"{stats[key]:,}")

tab1, tab2 = st.tabs(["Salary report", "Attendance errors"])
tab1.dataframe(report, hide_index=True)
tab2.dataframe(errors, hide_index=True)

st.download_button("Download payroll report", to_excel({"Payroll": report, "Errors": errors}),
                   f"payroll_{year}_{month:02d}.xlsx", type="primary")

if st.button("Generate AI summary (totals only, no names)"):
    try:
        st.write(ai_summary(stats))
    except Exception as ex:
        st.error(f"AI summary unavailable. Check GROQ_API_KEY. Details: {ex}")

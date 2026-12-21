import calendar, io
from datetime import date
import pandas as pd
import streamlit as st
from groq import Groq
from openpyxl.styles import Font, PatternFill

MODEL = "openai/gpt-oss-120b"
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

def template(days):
    """Sample workbook with made-up data, including deliberate errors."""
    emp = pd.DataFrame([
        ["E001", "Sample One", "Regular", "17", "Medical Officer", "Office A", "2020-01-15", "Hard", 90000, 10],
        ["E002", "Sample Two", "Contract", "16", "Nurse", "Office B", "2022-03-01", "Harder", 60000, 5],
        ["E003", "Sample Three", "Regular", "5", "Ward Boy", "Office C", "2019-07-10", "Hardest", 40000, 8],
        ["E004", "Sample Four", "Regular", "11", "Technician", "Office A", "2021-05-05", "", 50000, 12],
    ], columns=EMP_COLS)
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
    att = pd.DataFrame(rows, columns=["Employee ID"] + [str(d) for d in range(1, days + 1)])
    return to_excel({"Employees": emp, "Attendance": att})

def read_sheet(book, name):
    df = pd.read_excel(book, sheet_name=name, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    df["Employee ID"] = df["Employee ID"].fillna("").str.strip().str.upper()
    return df

def process(emp, att, year, month, deduct_aa):
    days = calendar.monthrange(year, month)[1]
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
        for d in range(1, days + 1):
            if pd.notna(joined) and pd.Timestamp(year, month, d) < joined:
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

last = date.today().replace(day=1) - pd.Timedelta(days=1)
year = st.sidebar.number_input("Year", 2020, 2100, last.year)
month = st.sidebar.selectbox("Month", range(1, 13), last.month - 1, format_func=lambda m: calendar.month_name[m])
deduct_aa = st.sidebar.checkbox("Deduct authorized absence", value=False)

st.download_button("Download sample Excel template",
                   template(calendar.monthrange(year, month)[1]), "payroll_template.xlsx")
st.caption("Codes: M, E, N = shifts | O = weekly off | H = holiday | PL = paid leave | "
           "UL = unpaid leave | AA = authorized absence | A = absent")
file = st.file_uploader("Upload muster roll (Excel with Employees and Attendance sheets)", type="xlsx")
if not file:
    st.stop()

try:
    book = pd.ExcelFile(file)
    emp, att = read_sheet(book, "Employees"), read_sheet(book, "Attendance")
    missing = [c for c in EMP_COLS if c not in emp.columns]
    missing += [str(d) for d in range(1, calendar.monthrange(year, month)[1] + 1) if str(d) not in att.columns]
    if missing:
        st.error("Missing columns: " + ", ".join(missing))
        st.stop()
    report, errors = process(emp, att, year, month, deduct_aa)
except (ValueError, KeyError) as ex:
    st.error(f"Could not read the file. Please use the template. Details: {ex}")
    st.stop()

if report.empty:
    st.warning("No employees found.")
    st.stop()

stats = {
    "Month": f"{calendar.month_name[month]} {year}",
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

"""Excel-backed storage for job applications (validated, atomic writes)."""
import os
import re
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

PATH = Path(os.getenv("TRACKER_FILE", "applications.xlsx"))
STATUSES = ["Applied", "Screening", "Interview Scheduled", "Interviewed", "Offer", "Rejected", "Withdrawn"]
COLUMNS = ["ID", "Company", "Job Title", "Location", "Date Applied", "Status", "Interview Date", "Interview Time",
           "Interview Type", "Job Link", "Job Description", "Notes", "Last Updated"]
LIMITS = {"Company": 100, "Job Title": 150, "Location": 100, "Interview Type": 50, "Job Link": 500,
          "Job Description": 30000, "Notes": 2000}
DATE_COLS = ["Date Applied", "Interview Date"]


class StoreError(Exception):
    pass


def parse_date(v):
    if v is None or v == "" or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        return date.fromisoformat(str(v).strip()[:10])
    except ValueError:
        raise StoreError(f"Invalid date '{v}'. Use YYYY-MM-DD.")


def _time(v):
    if hasattr(v, "strftime"):
        return v.strftime("%H:%M")
    v = "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v).strip()
    if re.fullmatch(r"\d{1,2}:\d{2}", v) and int(v.split(":")[0]) < 24 and int(v.split(":")[1]) < 60:
        return v.zfill(5)
    return ""


def normalize(df):
    df = df.copy()
    for c in COLUMNS:
        if c not in df:
            df[c] = None
    df = df[COLUMNS]
    for c in DATE_COLS:
        df[c] = df[c].map(lambda v: _safe_date(v))
    for c, n in LIMITS.items():
        df[c] = df[c].map(lambda v: "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v).strip()[:n])
    df["Status"] = df["Status"].where(df["Status"].isin(STATUSES), "Applied")
    df["Interview Time"] = df["Interview Time"].map(_time)
    df["Last Updated"] = df["Last Updated"].map(lambda v: "" if pd.isna(v) else str(v))
    ids = pd.to_numeric(df["ID"], errors="coerce")
    nxt = int(ids.max()) + 1 if ids.notna().any() else 1
    for i in ids[ids.isna()].index:
        ids[i], nxt = nxt, nxt + 1
    df["ID"] = ids.astype(int)
    return df.reset_index(drop=True)


def _safe_date(v):
    try:
        return parse_date(v)
    except StoreError:
        return None


def load():
    if not PATH.exists():
        return normalize(pd.DataFrame(columns=COLUMNS))
    try:
        return normalize(pd.read_excel(PATH, sheet_name="Applications", engine="openpyxl", dtype={"Interview Time": object}))
    except Exception as e:
        raise StoreError(f"Could not read {PATH} ({type(e).__name__}). Is it a tracker file?")


def save(df):
    df = normalize(df)
    wb = Workbook()
    ws = wb.active
    ws.title = "Applications"
    ws.append(COLUMNS)
    for c in ws[1]:
        c.font, c.fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1E40AF")
    for r, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            v = None if v == "" else v
            cell = ws.cell(r, j, v)
            cell.font = Font(name="Arial")
            if isinstance(v, str) and v.startswith("="):  # keep text as text (no formula injection)
                cell.data_type = "s"
            if COLUMNS[j - 1] in DATE_COLS:
                cell.number_format = "yyyy-mm-dd"
            if COLUMNS[j - 1] in ("Job Description", "Notes"):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([6, 22, 28, 18, 14, 20, 15, 12, 16, 30, 60, 30, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes, ws.auto_filter.ref = "A2", f"A1:M{max(len(df) + 1, 2)}"
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("F2:F1000")
    s = wb.create_sheet("Summary")
    s.append(["Status", "Count"])
    for i, st in enumerate(STATUSES, 2):
        s.cell(i, 1, st)
        s.cell(i, 2, f"=COUNTIF(Applications!F:F,A{i})")
    n = len(STATUSES) + 2
    s.cell(n, 1, "Total applications")
    s.cell(n, 2, "=COUNTA(Applications!A:A)-1")
    s.cell(n + 1, 1, "Upcoming interviews")
    s.cell(n + 1, 2, '=COUNTIF(Applications!G:G,">="&TODAY())')
    for c in s[1]:
        c.font, c.fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1E40AF")
    s.column_dimensions["A"].width = 26
    wb.calculation.fullCalcOnLoad = True
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=PATH.resolve().parent)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, PATH)
    except PermissionError:
        os.unlink(tmp)
        raise StoreError("Cannot write the Excel file — close it in Excel and try again.")


def add(company, job_title, date_applied=None, location="", job_link="", job_description="", notes=""):
    company, job_title = (company or "").strip(), (job_title or "").strip()
    if not company or not job_title:
        raise StoreError("Company and job title are required.")
    d = parse_date(date_applied) or date.today()
    df = load()
    dup = df[(df.Company.str.lower() == company.lower()) & (df["Job Title"].str.lower() == job_title.lower())
             & (df["Date Applied"] == d)]
    if len(dup):
        raise StoreError(f"Already tracked (ID {int(dup.ID.iloc[0])}).")
    row = {"ID": int(df.ID.max()) + 1 if len(df) else 1, "Company": company, "Job Title": job_title,
           "Location": location, "Date Applied": d, "Status": "Applied", "Job Link": job_link,
           "Job Description": job_description, "Notes": notes, "Last Updated": datetime.now().strftime("%Y-%m-%d %H:%M")}
    save(pd.concat([df, pd.DataFrame([row])], ignore_index=True))
    return row


def resolve(company, job_title=None):
    """Return the single matching ID or raise StoreError explaining the ambiguity."""
    df = load()
    m = df[df.Company.str.lower().str.contains(re.escape((company or "").lower().strip()))]
    if job_title:
        m = m[m["Job Title"].str.lower().str.contains(re.escape(job_title.lower().strip()))]
    if m.empty:
        raise StoreError(f"No application found for '{company}'.")
    if len(m) > 1:
        raise StoreError("Multiple matches, specify the job title: " +
                         "; ".join(f"ID {r.ID}: {r.Company} – {r._3}" for r in m.itertuples()))
    return int(m.ID.iloc[0])


def update(app_id, **fields):
    allowed = {"Status", "Interview Date", "Interview Time", "Interview Type", "Notes", "Job Description", "Location", "Job Link"}
    if set(fields) - allowed:
        raise StoreError("Field not editable.")
    if "Status" in fields and fields["Status"] not in STATUSES:
        raise StoreError(f"Status must be one of {STATUSES}")
    if "Interview Date" in fields:
        fields["Interview Date"] = parse_date(fields["Interview Date"])
    df = load()
    i = df.index[df.ID == app_id]
    if i.empty:
        raise StoreError("Application not found.")
    for k, v in fields.items():
        df.at[i[0], k] = v
    df.at[i[0], "Last Updated"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    save(df)
    return df.loc[i[0]].to_dict()


def delete(app_id):
    df = load()
    save(df[df.ID != app_id])


def upcoming(df, days=60):
    t = date.today()
    mask = df["Interview Date"].map(lambda d: d is not None and not pd.isna(d) and t <= d <= t + timedelta(days=days)).astype(bool)
    u = df[mask]
    return u.sort_values(["Interview Date", "Interview Time"])


def followups(df, days=7):
    cut = date.today() - timedelta(days=days)
    old = df["Date Applied"].map(lambda d: d is not None and not pd.isna(d) and d <= cut).astype(bool)
    return df[(df.Status == "Applied") & old]


def to_ics(df):
    esc = lambda s: str(s).replace("\\", "\\\\").replace(",", "\\,").replace(";", "\\;").replace("\n", "\\n")
    out = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Job Tracker//EN"]
    for r in upcoming(df, 365).to_dict("records"):
        d = r["Interview Date"]
        if r["Interview Time"]:
            h, m = map(int, r["Interview Time"].split(":"))
            start, end = datetime(d.year, d.month, d.day, h, m), datetime(d.year, d.month, d.day, h, m) + timedelta(hours=1)
            dt = [f"DTSTART:{start:%Y%m%dT%H%M%S}", f"DTEND:{end:%Y%m%dT%H%M%S}"]
        else:
            dt = [f"DTSTART;VALUE=DATE:{d:%Y%m%d}"]
        out += ["BEGIN:VEVENT", f"UID:job-{r['ID']}@tracker", f"DTSTAMP:{datetime.now():%Y%m%dT%H%M%S}", *dt,
                f"SUMMARY:{esc('Interview: ' + r['Company'] + ' – ' + r['Job Title'])}",
                f"LOCATION:{esc(r['Location'])}", f"DESCRIPTION:{esc(r['Interview Type'])}", "END:VEVENT"]
    return "\r\n".join(out + ["END:VCALENDAR"])
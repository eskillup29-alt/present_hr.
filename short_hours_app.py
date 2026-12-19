"""
Short Working-Hours Checker + Auto Mail  (Streamlit)

Run:
    pip install streamlit pandas openpyxl
    streamlit run short_hours_app.py

Daily upload:
    1) Present report   (.xlsx)  -> employee list, roster shift, status
    2) Punch report(s)  (.xlsx)  -> OUT and working hours are calculated from these punches
                                   (for night shift C also upload the next day's punch file)
    3) Master file      (.xlsx/.csv) -> emp id, name, mail, reporting manager, HOD

Shifts : A 06:00-14:00 | B 14:00-22:00 | C 22:00-06:00(+1) | G 08:00-17:00 (1 hr break)
"""
import re
import smtplib
import ssl
from datetime import date, datetime, time as dtime, timedelta
from email.message import EmailMessage
from html import escape
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Short Working Hours Checker", page_icon="⏱️", layout="wide")

# --------------------------------------------------------------------------------------
# CONSTANTS
# --------------------------------------------------------------------------------------
SHIFT_START = {"A": 6 * 60, "G": 8 * 60, "B": 14 * 60, "C": 22 * 60}  # minutes from midnight
SHIFT_TEXT = {
    "A": "A (06:00-14:00)",
    "B": "B (14:00-22:00)",
    "C": "C (22:00-06:00 next day)",
    "G": "G (08:00-17:00)",
}
# Present-report shift codes -> shift type  (GF / GG both treated as G)
ROSTER_MAP = {"A": "A", "AA": "A", "B": "B", "BB": "B", "C": "C", "CC": "C",
              "G": "G", "GG": "G", "GF": "G"}

ST_OK, ST_SHORT, ST_MISS, ST_PEND, ST_NOPUNCH = (
    "OK", "SHORT", "MISSING PUNCH", "PENDING NIGHT", "NO PUNCH")
IN_PRESENT, IN_PUNCH = "Present file In Time", "Punch file (auto-detect)"
ICON = {ST_OK: "🟢 OK", ST_SHORT: "🔴 SHORT", ST_MISS: "🟠 MISSING PUNCH",
        ST_PEND: "🟡 PENDING NIGHT", ST_NOPUNCH: "⚪ NO PUNCH"}

EMAIL_RE = re.compile(r"[^@\s;,<>]+@[^@\s;,<>]+\.[^@\s;,<>]+")


# --------------------------------------------------------------------------------------
# SMALL HELPERS
# --------------------------------------------------------------------------------------
def is_blank(x) -> bool:
    if x is None:
        return True
    try:
        return bool(pd.isna(x))
    except (TypeError, ValueError):
        return False


def norm_id(x) -> str:
    if is_blank(x):
        return ""
    s = str(x).strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s.upper()


def to_minutes(x):
    """'05:50' / 29:58 / datetime.time / Excel fraction -> minutes (int) or None."""
    if is_blank(x):
        return None
    if isinstance(x, datetime):
        return x.hour * 60 + x.minute
    if isinstance(x, dtime):
        return x.hour * 60 + x.minute
    if isinstance(x, (int, float)):
        return int(round((float(x) % 1) * 1440))
    m = re.match(r"^\s*(\d{1,2})\s*[:.]\s*(\d{2})", str(x))
    if m:
        return int(m.group(1)) * 60 + int(m.group(2))
    return None


def fmt_hm(minutes) -> str:
    if minutes is None:
        return ""
    minutes = int(round(minutes))
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def fmt_dt(t: datetime, ref: date) -> str:
    return t.strftime("%H:%M")


def parse_report_date(lines):
    for line in lines:
        m = re.search(r"(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]{3,9})\.?\s+(\d{4})", str(line))
        if m:
            try:
                return datetime.strptime(f"{m.group(1)} {m.group(2)[:3].title()} {m.group(3)}",
                                         "%d %b %Y").date()
            except ValueError:
                continue
    return None


def roster_type(code):
    c = str(code or "").strip().upper()
    if c in ROSTER_MAP:
        return ROSTER_MAP[c]
    return c[0] if c and c[0] in "ABCG" else None


# --------------------------------------------------------------------------------------
# READ PRESENT / PUNCH REPORT  (title lines on top, header row somewhere, 'Total Records' at bottom)
# --------------------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def read_report(file_bytes: bytes):
    raw = pd.read_excel(BytesIO(file_bytes), header=None, dtype=object)
    head_lines = [str(v) for v in raw.head(8).fillna("").values.flatten() if str(v).strip()]
    rdate = parse_report_date([l for l in head_lines if "as of" in l.lower()] or head_lines)

    rows, header, dept = [], None, None
    for _, r in raw.iterrows():
        vals = list(r.values)
        first = "" if is_blank(vals[0]) else str(vals[0]).strip()
        if first.lower().startswith("department") and ":" in first:
            dept = first.split(":", 1)[1].strip()
            continue
        low = [str(v).strip().lower() for v in vals if not is_blank(v)]
        if "code" in low and "name" in low:
            header = [("" if is_blank(v) else str(v).strip()) for v in vals]
            continue
        if header is None:
            continue
        d = dict(zip(header, vals))
        if is_blank(d.get("Code")) or is_blank(d.get("Name")):
            continue
        d["_dept"] = dept
        rows.append(d)
    return pd.DataFrame(rows), rdate


def collect_punches(punch_frames):
    """punch_frames: list of (df, date)  ->  {emp_id: [datetime,...]}"""
    out = {}
    for df, pdate in punch_frames:
        pcols = [c for c in df.columns if str(c).lower().startswith("punch")]
        for _, r in df.iterrows():
            key = norm_id(r.get("Code"))
            for c in pcols:
                m = to_minutes(r.get(c))
                if m is not None:
                    out.setdefault(key, []).append(
                        datetime.combine(pdate, dtime(0, 0)) + timedelta(minutes=m))
    return out


# --------------------------------------------------------------------------------------
# CORE LOGIC
# --------------------------------------------------------------------------------------
def dedupe_cluster(times, minutes):
    out = []
    for t in sorted(set(times)):
        if out and (t - out[-1]) <= timedelta(minutes=minutes):
            continue
        out.append(t)
    return out


def build_sessions(times, max_span_h):
    sessions, cur = [], []
    for t in times:
        if cur and (t - cur[0]) > timedelta(hours=max_span_h):
            sessions.append(cur)
            cur = []
        cur.append(t)
    if cur:
        sessions.append(cur)
    return sessions


def guess_shift(first: datetime) -> str:
    m = first.hour * 60 + first.minute
    best, best_d = None, None
    for k, s in SHIFT_START.items():
        d = abs(m - s)
        d = min(d, 1440 - d)
        if best_d is None or d < best_d:
            best, best_d = k, d
    return best


def business_date(first: datetime, shift: str) -> date:
    # C-shift punch after midnight belongs to the shift that started previous evening
    if shift == "C" and first.hour * 60 + first.minute < 12 * 60:
        return first.date() - timedelta(days=1)
    return first.date()


# IN-time windows (minutes from midnight) in which a punch can be the start of the ROSTERED shift
ROSTER_IN_WINDOW = {"A": (180, 660), "G": (300, 780), "B": (660, 1140)}


def pick_session(sessions, report_date, rtype, times=None, max_span_h=12.0):
    cands = []
    for s in sessions:
        g = guess_shift(s[0])
        if business_date(s[0], g) == report_date:
            cands.append((s, g))
    if not cands:
        return None, None
    # lone early-morning punch = OUT of previous night shift -> ignore
    tails = [c for c in cands if len(c[0]) == 1 and c[0][0].hour < 8]
    real = [c for c in cands if c not in tails]
    if tails and (real or rtype == "C"):
        cands = real
    if not cands:
        return None, None
    matched = [c for c in cands if c[1] == rtype]
    pool = matched or cands
    best = max(pool, key=lambda c: (len(c[0]), c[0][-1] - c[0][0]))

    # Roster says X but greedy session looks like another shift (e.g. stray early punch before a
    # B-shift IN): re-anchor on the first punch inside the rostered shift's IN window.
    if times and rtype in ROSTER_IN_WINDOW and best[1] != rtype:
        lo, hi = ROSTER_IN_WINDOW[rtype]
        start = next((t for t in times if t.date() == report_date
                      and lo <= t.hour * 60 + t.minute < hi), None)
        if start is not None:
            alt = [t for t in times if start <= t <= start + timedelta(hours=max_span_h)]
            if len(alt) >= 2:
                return alt, guess_shift(alt[0])
    return best


def session_from_present_in(in_value, times, report_date, cfg):
    """IN = 'In Time' of the Present file; the rest of the session (OUT etc.) comes from the punches."""
    m = to_minutes(in_value)
    if m is None:
        return None, None, "No IN time in the Present file"
    in_dt = datetime.combine(report_date, dtime(0, 0)) + timedelta(minutes=m)
    tol = timedelta(minutes=max(cfg["dedupe_min"], 5))
    near = [t for t in times if abs(t - in_dt) <= tol]
    note = ""
    if near:
        start = near[0]
    else:
        start, note = in_dt, "Present-file IN not found in punch file"
    sess = [start] + [t for t in times if t > start and (t - start) <= timedelta(hours=cfg["max_span_h"])]
    return sess, guess_shift(start), note


def compute_report(present_df, punches, report_date, loaded_dates, cfg):
    next_loaded = (report_date + timedelta(days=1)) in loaded_dates
    req_min = int(round(cfg["min_hours"] * 60))
    rows = []
    for _, p in present_df.iterrows():
        status_code = str(p.get("Status", "")).strip().upper()
        if status_code in ("A", "AB", "ABSENT"):
            continue
        emp = norm_id(p.get("Code"))
        roster = str(p.get("Shift", "") or "").strip().upper()
        rtype = roster_type(roster)
        times = dedupe_cluster(punches.get(emp, []), cfg["dedupe_min"])
        sessions = build_sessions(times, cfg["max_span_h"])
        in_note = ""
        if cfg.get("in_source") == IN_PRESENT:
            sess, shift, in_note = session_from_present_in(p.get("In Time"), times, report_date, cfg)
        else:
            sess, shift = pick_session(sessions, report_date, rtype, times, cfg["max_span_h"])

        row = {
            "Emp ID": emp, "Name": re.sub(r"\s+", " ", str(p.get("Name", ""))).strip(),
            "Department": p.get("Department") or p.get("_dept") or "",
            "Roster Shift": roster, "Worked Shift": "", "IN": "", "OUT": "", "Punches": 0,
            "Net Hrs": "", "Short By": "", "Status": ST_NOPUNCH, "Basis": "", "Remark": "",
            "Present-File Hrs": "" if is_blank(p.get("WorkHrs")) else str(p.get("WorkHrs")),
            "All Punches": " | ".join(t.strftime("%H:%M") for t in times),
            "_net": None,
        }
        if sess is None:
            row["Remark"] = in_note or "No usable punch for this date"
            rows.append(row)
            continue

        n = len(sess)
        first, last = sess[0], sess[-1]
        row.update({"Worked Shift": shift, "IN": fmt_dt(first, report_date), "Punches": n})
        remark = [in_note] if in_note else []
        if rtype and rtype != shift:
            remark.append(f"Roster {rtype} but punches match {shift}")

        if shift == "C" and last.date() <= report_date and not next_loaded:
            row["Status"] = ST_PEND
            remark.append("Night shift: the OUT punch is in the next day's file (upload the next day's punch file)")
        elif n == 1:
            row["Status"] = ST_MISS
            remark.append("Only 1 punch found - IN or OUT is missing")
        else:
            row["OUT"] = fmt_dt(last, report_date)
            if cfg["method"] == "First IN - Last OUT":
                brk = cfg["break_min"].get(shift, 0)
                net = max(int((last - first).total_seconds() // 60) - brk, 0)
                row["Basis"] = "First IN to Last OUT" + (f" minus {brk} min break" if brk else "")
                if brk:
                    remark.append(f"{brk} min break deducted")
            else:  # sum of IN/OUT pairs
                if n % 2:
                    net = None
                    row["Status"] = ST_MISS
                    remark.append("Odd number of punches - pair incomplete")
                else:
                    parts = [(sess[i], sess[i + 1]) for i in range(0, n, 2)]
                    mins = [int((b - a).total_seconds() // 60) for a, b in parts]
                    net = sum(mins)
                    row["Basis"] = "\n".join(
                        f"{fmt_dt(a, report_date)} - {fmt_dt(b, report_date)} ({fmt_hm(m)})"
                        for (a, b), m in zip(parts, mins))
            if net is not None:
                row["_net"] = net
                row["Net Hrs"] = fmt_hm(net)
                if net + cfg["tolerance_min"] >= req_min:
                    row["Status"] = ST_OK
                else:
                    row["Status"] = ST_SHORT
                    row["Short By"] = fmt_hm(req_min - net)
        row["Remark"] = "; ".join(remark)
        rows.append(row)
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------------------
# MASTER FILE (emp -> mail, reporting manager, HOD)
# --------------------------------------------------------------------------------------
def read_master(file):
    data = file.getvalue()
    if file.name.lower().endswith(".csv"):
        return pd.read_csv(BytesIO(data), dtype=object)
    return pd.read_excel(BytesIO(data), dtype=object)


def guess_master_cols(cols):
    norm = {c: re.sub(r"[^a-z0-9]", "", str(c).lower()) for c in cols}
    MGR = ("manager", "report", "rm", "mgr")

    def find(all_=(), any_=(), any2=(), excl=()):
        for c, n in norm.items():
            if (all(t in n for t in all_) and (not any_ or any(t in n for t in any_))
                    and (not any2 or any(t in n for t in any2))
                    and not any(t in n for t in excl)):
                return c
        return None

    return {
        "emp_id": find(any_=("empid", "employeeid", "empcode", "empno", "code", "id"),
                       excl=MGR + ("hod", "mail")),
        "emp_name": find(("name",), excl=MGR + ("hod", "mail")),
        "emp_mail": find(("mail",), excl=MGR + ("hod",)),
        "mgr_id": find(any_=MGR, any2=("id", "code", "empno", "emp"), excl=("hod", "mail", "name")),
        "mgr_name": find(("name",), any_=MGR, excl=("hod", "mail")),
        "mgr_mail": find(("mail",), any_=MGR, excl=("hod",)),
        "hod_id": find(("hod",), any_=("id", "code", "empno", "emp"), excl=("mail", "name")),
        "hod_name": find(("hod", "name")),
        "hod_mail": find(("hod", "mail")),
    }


def build_lookup(master, cm):
    def g(r, key):
        c = cm.get(key)
        return None if not c else r.get(c)

    by_id = {}
    for _, r in master.iterrows():
        k = norm_id(g(r, "emp_id"))
        if k:
            by_id[k] = {
                "name": g(r, "emp_name"), "mail": g(r, "emp_mail"),
                "mgr_id": g(r, "mgr_id"), "mgr_name": g(r, "mgr_name"), "mgr_mail": g(r, "mgr_mail"),
                "hod_id": g(r, "hod_id"), "hod_name": g(r, "hod_name"), "hod_mail": g(r, "hod_mail"),
            }
    # fallback: manager / HOD mail missing but their own row exists in master
    for v in by_id.values():
        for pre in ("mgr", "hod"):
            if is_blank(v[f"{pre}_mail"]) and not is_blank(v[f"{pre}_id"]):
                other = by_id.get(norm_id(v[f"{pre}_id"]))
                if other:
                    v[f"{pre}_mail"] = other["mail"]
    return by_id


def emails_of(x):
    return [] if is_blank(x) else EMAIL_RE.findall(str(x))


def resolve_recipients(info):
    emp, mgr, hod = (emails_of(info.get(k)) for k in ("mail", "mgr_mail", "hod_mail")) if info else ([], [], [])
    to = emp or mgr or hod
    cc, seen = [], {a.lower() for a in to}
    for a in mgr + hod:
        if a.lower() not in seen:
            cc.append(a)
            seen.add(a.lower())
    return to, cc


# --------------------------------------------------------------------------------------
# MAIL
# --------------------------------------------------------------------------------------
def mail_content(row, report_date, min_hours, signature, test_note=""):
    d = report_date.strftime("%d-%b-%Y")
    short = row["Status"] == ST_SHORT
    if short:
        subject = f"Short working hours on {d} - {row['Name']} ({row['Emp ID']})"
        intro = (f"As per punch records, working hours on <b>{d}</b> were "
                 f"<b>less than {min_hours:g} hours</b>.")
    else:
        subject = f"Punch record issue on {d} - {row['Name']} ({row['Emp ID']})"
        intro = (f"As per punch records for <b>{d}</b>, the attendance status is "
                 f"<b>{escape(row['Status'])}</b>. Please verify / regularize.")
    cells = [("Employee", f"{escape(str(row['Name']))} ({escape(str(row['Emp ID']))})"),
             ("Date", d), ("Shift worked", SHIFT_TEXT.get(row["Worked Shift"], row["Worked Shift"] or "-")),
             ("IN", row["IN"] or "-"), ("OUT", row["OUT"] or "-"),
             ("Punches", escape(str(row["All Punches"]) or "-")),
             ("Net working hrs", row["Net Hrs"] or "-"),
             ("Calculation basis (in time - out time (working hr) + ...)", escape(str(row.get("Basis") or "-")).replace("\n", "<br>")),
             ("Short by", row["Short By"] or "-")]
    table = "".join(
        f"<tr><td style='padding:4px 10px;border:1px solid #ccc;background:#f4f4f4'><b>{k}</b></td>"
        f"<td style='padding:4px 10px;border:1px solid #ccc'>{v}</td></tr>" for k, v in cells)
    html = (f"<div style='font-family:Arial,sans-serif;font-size:14px'>{test_note}"
            f"<p>Dear {escape(str(row['Name']))},</p><p>{intro}</p>"
            f"<table style='border-collapse:collapse'>{table}</table>"
            f"<p>Kindly clarify / take necessary action with your reporting manager.</p>"
            f"<p>Regards,<br>{escape(signature)}</p></div>")
    text = re.sub(r"<[^>]+>", "", html.replace("</tr>", "\n").replace("</p>", "\n"))
    return subject, html, text


def send_messages(cfg, jobs):
    """jobs: list of dict(emp, to, cc, subject, html, text). Returns list of result dicts."""
    results = []
    try:
        ctx = ssl.create_default_context()
        if cfg["security"] == "SSL (465)":
            server = smtplib.SMTP_SSL(cfg["host"], cfg["port"], context=ctx, timeout=30)
        else:
            server = smtplib.SMTP(cfg["host"], cfg["port"], timeout=30)
            server.ehlo()
            if cfg["security"] == "STARTTLS (587)":
                server.starttls(context=ctx)
                server.ehlo()
        if cfg["user"]:
            server.login(cfg["user"], cfg["password"])
    except Exception as e:  # noqa: BLE001
        return [{"Ref": j["emp"], "To": ", ".join(j["to"]), "CC": ", ".join(j["cc"]),
                 "Result": f"FAILED (connect/login): {e}"} for j in jobs]

    for j in jobs:
        try:
            msg = EmailMessage()
            msg["From"] = f'{cfg["from_name"]} <{cfg["from_addr"]}>' if cfg["from_name"] else cfg["from_addr"]
            msg["To"] = ", ".join(j["to"])
            if j["cc"]:
                msg["Cc"] = ", ".join(j["cc"])
            msg["Subject"] = j["subject"]
            msg.set_content(j["text"])
            msg.add_alternative(j["html"], subtype="html")
            if j.get("attachment"):
                data, fname = j["attachment"]
                msg.add_attachment(data, maintype="application",
                                   subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   filename=fname)
            server.send_message(msg, to_addrs=j["to"] + j["cc"])
            res = "SENT"
        except Exception as e:  # noqa: BLE001
            res = f"FAILED: {e}"
        results.append({"Ref": j["emp"], "To": ", ".join(j["to"]),
                        "CC": ", ".join(j["cc"]), "Result": res})
    try:
        server.quit()
    except Exception:  # noqa: BLE001
        pass
    return results


# --------------------------------------------------------------------------------------
# EXCEL EXPORT
# --------------------------------------------------------------------------------------
def to_excel(sheets: dict) -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as xw:
        for name, d in sheets.items():
            name = name[:31]
            d.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for i, col in enumerate(d.columns, 1):
                w = max([len(str(col))] + [len(str(v)) for v in d[col].head(300)]) + 2
                letter = get_column_letter(i)
                ws.column_dimensions[letter].width = min(w, 50)
                if str(col) == "Basis":
                    ws.column_dimensions[letter].width = 30
                    for cell in ws[letter][1:]:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")
                        lines = str(cell.value or "").count("\n") + 1
                        if lines > 1:
                            ws.row_dimensions[cell.row].height = 15 * lines
            ws.freeze_panes = "A2"
    return bio.getvalue()


# --------------------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------------------
def get_secret_smtp():
    try:
        return dict(st.secrets.get("smtp", {}))
    except Exception:  # noqa: BLE001
        return {}


def employee_mail_tab(res, lookup, report_date, min_hours, signature, smtp_cfg, smtp_user, from_addr):
    send_status = st.multiselect("Send mail for which status?", [ST_SHORT, ST_MISS, ST_NOPUNCH, ST_PEND],
                                 default=[ST_SHORT])
    cand = res[res["Status"].isin(send_status)]
    if cand.empty:
        st.success("No employee with the selected status - no mail needed.")
        return

    plan = []
    for _, r in cand.iterrows():
        info = lookup.get(r["Emp ID"])
        to, cc = resolve_recipients(info)
        issue = ("Not in master file" if info is None else
                 "No email found" if not to else
                 "Employee mail missing (sent to manager)" if not emails_of(info.get("mail")) else "")
        plan.append({"Send": bool(to), "Emp ID": r["Emp ID"], "Name": r["Name"], "Status": r["Status"],
                     "Net Hrs": r["Net Hrs"], "Short By": r["Short By"],
                     "To": ", ".join(to), "CC (Manager+HOD)": ", ".join(cc), "Issue": issue})
    plan_df = pd.DataFrame(plan)
    edited = st.data_editor(
        plan_df, hide_index=True, width="stretch", key="mail_plan",
        disabled=[c for c in plan_df.columns if c != "Send"],
        column_config={"Send": st.column_config.CheckboxColumn("Send")})
    chosen = edited[edited["Send"]]
    st.write(f"**{len(chosen)}** mail(s) selected.")

    # preview
    if not chosen.empty:
        pv_id = st.selectbox("Preview", chosen["Emp ID"].tolist(),
                             format_func=lambda i: f"{i} - {res.loc[res['Emp ID'] == i, 'Name'].iloc[0]}")
        prow = res[res["Emp ID"] == pv_id].iloc[0]
        subj, html, _ = mail_content(prow, report_date, min_hours, signature)
        with st.expander("Mail preview", expanded=False):
            st.markdown(f"**Subject:** {subj}")
            st.markdown(html, unsafe_allow_html=True)

    test_mode = st.checkbox("Test mode - send all mails only to the test address")
    test_addr = st.text_input("Test address", from_addr or smtp_user) if test_mode else ""
    confirm = st.checkbox(f"Confirm: send {len(chosen)} mail(s)")
    if st.button("🚀 Send mails", type="primary",
                 disabled=chosen.empty or not confirm or not smtp_cfg["host"] or not smtp_cfg["from_addr"]):
        if test_mode and not EMAIL_RE.fullmatch(test_addr.strip()):
            st.error("Please enter a valid test address.")
            return
        jobs = []
        for _, r in chosen.iterrows():
            row = res[res["Emp ID"] == r["Emp ID"]].iloc[0]
            to = emails_of(r["To"])
            cc = emails_of(r["CC (Manager+HOD)"])
            note = ""
            if test_mode:
                note = (f"<p style='background:#fff3cd;padding:6px'><b>TEST MODE</b> - original To: "
                        f"{escape(', '.join(to))} | CC: {escape(', '.join(cc))}</p>")
                to, cc = [test_addr.strip()], []
            subject, html, text = mail_content(row, report_date, min_hours, signature, note)
            if test_mode:
                subject = "[TEST] " + subject
            jobs.append(dict(emp=r["Emp ID"], to=to, cc=cc, subject=subject, html=html, text=text))
        with st.spinner("Sending mails..."):
            log = pd.DataFrame(send_messages(smtp_cfg, jobs))
        ok = int((log["Result"] == "SENT").sum())
        (st.success if ok == len(log) else st.warning)(f"{ok}/{len(log)} mail sent.")
        st.dataframe(log, hide_index=True, width="stretch")
        st.download_button("⬇️ Mail log (CSV)", log.to_csv(index=False).encode("utf-8"),
                           file_name=f"mail_log_{report_date:%Y%m%d}.csv", mime="text/csv")


def mail_consolidated(df, mgr_name, report_date, min_hours, method, signature, note=""):
    d = report_date.strftime("%d-%b-%Y")
    subject = f"Short working hours report {d} - {len(df)} employee(s) - {mgr_name}"
    cols = ["Sr", "Emp ID", "Name", "Department", "Worked Shift", "IN", "OUT", "Net Hrs", "Basis",
            "Short By", "Status"]
    th = "".join(f"<th style='padding:4px 8px;border:1px solid #ccc;background:#1F4E78;color:#fff'>"
                 f"{'Calculation basis (in time - out time (working hr) + ...)' if c == 'Basis' else c}</th>" for c in cols)
    trs = "".join("<tr>" + "".join(
        f"<td style='padding:4px 8px;border:1px solid #ccc;vertical-align:top;white-space:nowrap'>"
        f"{escape(str(r[c])).replace(chr(10), '<br>')}</td>" for c in cols) + "</tr>"
        for _, r in df.iterrows())
    html = (f"<div style='font-family:Arial,sans-serif;font-size:13px'>{note}"
            f"<p>Dear {escape(str(mgr_name))},</p>"
            f"<p>Following employee(s) from your team had <b>working hours less than {min_hours:g} hrs</b> "
            f"on <b>{d}</b> as per punch records ({escape(method)}). Detailed Excel is attached.</p>"
            f"<p><b><I>Note: If any employee listed below was on OT/ WO/ OD/ Half day leave, please exclude their name from consideration.</p>"
            f"<table style='border-collapse:collapse'><tr>{th}</tr>{trs}</table>"
            f"<p>Kindly review and take necessary action.</p><p>Regards,<br>{escape(signature)}</p></div>")
    text = re.sub(r"<[^>]+>", "", html.replace("</tr>", "\n").replace("</p>", "\n"))
    return subject, html, text


def build_groups(cand, lookup):
    """Group short employees by reporting-manager mail (fallback: HOD)."""
    groups, unassigned = {}, []
    for _, r in cand.iterrows():
        info = lookup.get(r["Emp ID"]) or {}
        mgr, hod = emails_of(info.get("mgr_mail")), emails_of(info.get("hod_mail"))
        to = mgr or hod
        if not to:
            unassigned.append(r["Emp ID"])
            continue
        key = ",".join(sorted(a.lower() for a in to))
        g = groups.setdefault(key, {"to": to, "hod": [],
                                    "name": (info.get("mgr_name") if mgr else info.get("hod_name")) or "Sir/Madam",
                                    "rows": []})
        for a in hod:
            if a.lower() not in {x.lower() for x in g["hod"]}:
                g["hod"].append(a)
        rec = r.to_dict()
        rec["Reporting Manager"] = "" if is_blank(info.get("mgr_name")) else str(info.get("mgr_name"))
        rec["Reporting Manager Mail"] = ", ".join(mgr)
        rec["HOD"] = "" if is_blank(info.get("hod_name")) else str(info.get("hod_name"))
        rec["HOD Mail"] = ", ".join(hod)
        g["rows"].append(rec)
    return groups, unassigned


CONS_COLS = ["Sr", "Emp ID", "Name", "Department", "Reporting Manager", "HOD", "Worked Shift", "IN", "OUT",
             "Net Hrs", "Short By", "Status", "Basis", "All Punches"]


def group_frame(rows):
    df = pd.DataFrame(rows).sort_values(["Department", "Name"], kind="stable").reset_index(drop=True)
    df.insert(0, "Sr", range(1, len(df) + 1))
    return df[CONS_COLS]


def group_excel(df):
    summ = df.groupby("Department").size().reset_index(name="Employees")
    return to_excel({"Short Hours": df, "Dept Summary": summ})


def consolidated_tab(res, lookup, report_date, min_hours, method, signature, smtp_cfg, smtp_user, from_addr):
    st.caption("One mail per reporting manager listing all short-hours employees of the team (Excel attached, with department). "
               "To: Reporting Manager, CC: HOD.")
    statuses = st.multiselect("Which status to include in the consolidated mail?", [ST_SHORT, ST_MISS, ST_NOPUNCH, ST_PEND],
                              default=[ST_SHORT], key="cons_status")
    cand = res[res["Status"].isin(statuses)]
    if cand.empty:
        st.success("No employee with the selected status.")
        return
    groups, unassigned = build_groups(cand, lookup)
    if unassigned:
        st.warning("No manager/HOD mail found (mail will not be sent): " + ", ".join(unassigned))
    if not groups:
        return
    keys = list(groups)
    frames = {k: group_frame(groups[k]["rows"]) for k in keys}

    all_df = pd.concat(frames.values(), ignore_index=True)
    all_df["Sr"] = range(1, len(all_df) + 1)
    st.download_button("⬇️ Download consolidated Excel (all managers)", group_excel(all_df),
                       file_name=f"consolidated_short_{report_date:%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="cons_dl_all")

    plan = pd.DataFrame([{
        "Send": True, "Reporting Manager": groups[k]["name"], "To": ", ".join(groups[k]["to"]),
        "CC (HOD)": ", ".join(a for a in groups[k]["hod"] if a.lower() not in {x.lower() for x in groups[k]["to"]}),
        "Employees": len(frames[k]),
        "Departments": ", ".join(sorted({str(x) for x in frames[k]["Department"] if str(x)}))} for k in keys])
    edited = st.data_editor(plan, hide_index=True, width="stretch", key="cons_plan",
                            disabled=[c for c in plan.columns if c != "Send"],
                            column_config={"Send": st.column_config.CheckboxColumn("Send")})
    sel = [k for k, send in zip(keys, edited["Send"]) if send]
    st.write(f"**{len(sel)}** consolidated mail(s) selected.")

    if sel:
        pv = st.selectbox("Preview", sel, format_func=lambda k: f"{groups[k]['name']} ({len(frames[k])})",
                          key="cons_pv")
        subj, html, _ = mail_consolidated(frames[pv], groups[pv]["name"], report_date, min_hours, method, signature)
        with st.expander("Mail preview"):
            st.markdown(f"**Subject:** {subj}")
            st.markdown(html, unsafe_allow_html=True)
            st.dataframe(frames[pv], hide_index=True, width="stretch")

    test_mode = st.checkbox("Test mode - send all mails only to the test address", key="cons_test")
    test_addr = st.text_input("Test address", from_addr or smtp_user, key="cons_test_addr") if test_mode else ""
    confirm = st.checkbox(f"Confirm: send {len(sel)} consolidated mail(s)", key="cons_confirm")
    if st.button("🚀 Send consolidated mails", type="primary", key="cons_send",
                 disabled=not sel or not confirm or not smtp_cfg["host"] or not smtp_cfg["from_addr"]):
        if test_mode and not EMAIL_RE.fullmatch(test_addr.strip()):
            st.error("Please enter a valid test address.")
            return
        jobs = []
        for k in sel:
            g, df = groups[k], frames[k]
            to = list(g["to"])
            cc = [a for a in g["hod"] if a.lower() not in {x.lower() for x in to}]
            note = ""
            if test_mode:
                note = (f"<p style='background:#fff3cd;padding:6px'><b>TEST MODE</b> - original To: "
                        f"{escape(', '.join(to))} | CC: {escape(', '.join(cc))}</p>")
                to, cc = [test_addr.strip()], []
            subject, html, text = mail_consolidated(df, g["name"], report_date, min_hours, method, signature, note)
            if test_mode:
                subject = "[TEST] " + subject
            fname = f"short_hours_{report_date:%Y%m%d}_{re.sub(r'[^A-Za-z0-9]+', '_', str(g['name']))}.xlsx"
            jobs.append(dict(emp=g["name"], to=to, cc=cc, subject=subject, html=html, text=text,
                             attachment=(group_excel(df), fname)))
        with st.spinner("Sending mails..."):
            log = pd.DataFrame(send_messages(smtp_cfg, jobs))
        ok = int((log["Result"] == "SENT").sum())
        (st.success if ok == len(log) else st.warning)(f"{ok}/{len(log)} mail sent.")
        st.dataframe(log, hide_index=True, width="stretch")


def main():
    st.title("⏱️ Short Working-Hours Checker + Auto Mail")
    st.caption("Shift A 06-14 · B 14-22 · C 22-06(+1) · G 08-17 (1 hr break). "
               "IN time follows the selected source; OUT and hours come from the punch file (the WorkHrs of the Present file is not used).")

    # ---------------- sidebar settings ----------------
    sec = get_secret_smtp()
    with st.sidebar:
        st.header("⚙️ Settings")
        min_hours = st.number_input("Minimum working hours", 1.0, 24.0, 8.0, 0.25)
        tolerance = st.number_input("Tolerance (minutes)", 0, 60, 15,
                                    help="0 = strict. 5 = treat 7:55 as OK.")
        in_source = st.selectbox("IN time source", [IN_PRESENT, IN_PUNCH],
                                 help="Present file In Time: IN is taken from the 'In Time' column of the Present file; "
                                      "OUT and the other punches come from the punch file. "
                                      "Punch file: IN is auto-detected from the punches.")
        method = st.selectbox("Hours calculation",
                              ["Sum of IN/OUT pairs", "First IN - Last OUT"],
                              help="Sum of IN/OUT pairs: adds up each IN-OUT pair (time spent outside between pairs is not counted). "
                                   "First IN - Last OUT: first punch to last punch (minus break).")
        st.markdown("**Break deduction (minutes)**")
        b1, b2, b3, b4 = st.columns(4)
        break_min = {"A": b1.number_input("A", 0, 180, 0), "B": b2.number_input("B", 0, 180, 0),
                     "C": b3.number_input("C", 0, 180, 0), "G": b4.number_input("G", 0, 180, 60)}
        dedupe_min = st.number_input("Duplicate punch window (min)", 0, 30, 5,
                                     help="Repeat punches within this many minutes are treated as one.")
        max_span_h = st.number_input("Max hours in one shift session", 8.0, 20.0, 12.0, 0.5,
                                     help="A gap longer than this starts a new shift "
                                          "(e.g. 06:10 and 21:45 are separate shifts).")
        cfg = dict(min_hours=min_hours, tolerance_min=int(tolerance), method=method, in_source=in_source,
                   break_min=break_min, dedupe_min=int(dedupe_min), max_span_h=float(max_span_h))

        st.header("✉️ SMTP (mail server)")
        host = st.text_input("SMTP host", sec.get("host", "smtp.office365.com"))
        security = st.selectbox("Security", ["STARTTLS (587)", "SSL (465)", "None (25)"],
                                index=["STARTTLS (587)", "SSL (465)", "None (25)"].index(
                                    sec.get("security", "STARTTLS (587)")))
        port = st.number_input("Port", 1, 65535,
                               int(sec.get("port", {"STARTTLS (587)": 587, "SSL (465)": 465}.get(security, 25))))
        smtp_user = st.text_input("Login user", sec.get("user", ""))
        smtp_pwd = st.text_input("Password / App password", sec.get("password", ""), type="password")
        from_addr = st.text_input("From address", sec.get("from_addr", smtp_user))
        from_name = st.text_input("From name", sec.get("from_name", "HR / Attendance"))
        signature = st.text_input("Mail signature", sec.get("signature", "Time office, JK Paper Ltd."))
        smtp_cfg = dict(host=host, port=int(port), security=security, user=smtp_user,
                        password=smtp_pwd, from_addr=from_addr or smtp_user, from_name=from_name)

    # ---------------- uploads ----------------
    c1, c2, c3 = st.columns(3)
    present_file = c1.file_uploader("1️⃣ Present report", type=["xlsx", "xls"])
    punch_files = c2.file_uploader("2️⃣ Punch report(s)  (also the next day's file for night shift)",
                                   type=["xlsx", "xls"], accept_multiple_files=True)
    master_file = c3.file_uploader("3️⃣ Employee / Manager / HOD master", type=["xlsx", "xls", "csv"])

    if not present_file or not punch_files:
        st.info("Please upload the Present report and at least one Punch report.")
        return

    try:
        present_df, present_date = read_report(present_file.getvalue())
        punch_frames = []
        for f in punch_files:
            df, d = read_report(f.getvalue())
            if d is None:
                d = st.date_input(f"Date of punch file: {f.name}", key=f"pd_{f.name}")
            punch_frames.append((df, d))
    except Exception as e:  # noqa: BLE001
        st.error(f"Could not read the file: {e}")
        return
    if present_df.empty:
        st.error("No employee rows found in the Present file (check the 'Code' and 'Name' headers).")
        return

    loaded_dates = {d for _, d in punch_frames}
    report_date = st.date_input("Report date", present_date or min(loaded_dates))
    st.write(f"**Report date:** {report_date:%d-%b-%Y}  |  **Punch files loaded for:** "
             + ", ".join(f"{d:%d-%b}" for d in sorted(loaded_dates)))
    if report_date not in loaded_dates:
        st.error("The punch file for the report date is not uploaded - the result would be wrong.")
        return

    punches = collect_punches(punch_frames)
    res = compute_report(present_df, punches, report_date, loaded_dates, cfg)

    # employees in punch file but not in present file
    present_ids = {norm_id(c) for c in present_df["Code"]}
    extra = sorted({norm_id(c) for df, _ in punch_frames for c in df["Code"]} - present_ids)

    # ---------------- results ----------------
    counts = res["Status"].value_counts()
    m = st.columns(6)
    m[0].metric("Total checked", len(res))
    for col, key in zip(m[1:], [ST_OK, ST_SHORT, ST_MISS, ST_PEND, ST_NOPUNCH]):
        col.metric(ICON[key], int(counts.get(key, 0)))

    show_cols = ["Emp ID", "Name", "Department", "Roster Shift", "Worked Shift", "IN", "OUT",
                 "Punches", "Net Hrs", "Short By", "Status", "Basis", "Remark", "Present-File Hrs", "All Punches"]
    view = res.copy()
    view["Status"] = view["Status"].map(ICON)
    view["Basis"] = view["Basis"].str.replace("\n", " | ", regex=False)
    tabs = st.tabs(["🔴 Short", "🟠 Missing / No punch", "🟡 Pending night", "📋 All"])
    with tabs[0]:
        st.dataframe(view[res["Status"] == ST_SHORT][show_cols], hide_index=True, width="stretch")
    with tabs[1]:
        st.dataframe(view[res["Status"].isin([ST_MISS, ST_NOPUNCH])][show_cols],
                     hide_index=True, width="stretch")
    with tabs[2]:
        st.dataframe(view[res["Status"] == ST_PEND][show_cols], hide_index=True, width="stretch")
    with tabs[3]:
        st.dataframe(view[show_cols], hide_index=True, width="stretch")
    if extra:
        with st.expander(f"In the punch file but not in the Present file ({len(extra)})"):
            st.write(", ".join(extra))

    export = res[show_cols]
    st.download_button(
        "⬇️ Download Excel report",
        to_excel({"All": export, "Short": export[export["Status"] == ST_SHORT],
                  "Missing-NoPunch": export[export["Status"].isin([ST_MISS, ST_NOPUNCH])],
                  "PendingNight": export[export["Status"] == ST_PEND]}),
        file_name=f"working_hours_{report_date:%Y%m%d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # ---------------- mail section ----------------
    st.divider()
    st.subheader("✉️ Mail trigger (Employee + Reporting Manager + HOD)")
    if not master_file:
        st.info("Upload the 3rd file (master) to send mails.")
        return
    try:
        master = read_master(master_file)
    except Exception as e:  # noqa: BLE001
        st.error(f"Could not read the master file: {e}")
        return

    guess = guess_master_cols(master.columns)
    labels = {"emp_id": "Emp ID", "emp_name": "Emp name", "emp_mail": "Emp mail",
              "mgr_id": "Report manager emp ID", "mgr_name": "Report manager name",
              "mgr_mail": "Report manager mail", "hod_id": "HOD emp ID", "hod_name": "HOD name",
              "hod_mail": "HOD mail"}
    with st.expander("Master file column mapping (please verify)", expanded=not (
            guess["emp_id"] and guess["emp_mail"])):
        opts = ["(none)"] + list(master.columns)
        cm = {}
        cols3 = st.columns(3)
        for i, (k, lab) in enumerate(labels.items()):
            default = opts.index(guess[k]) if guess[k] in opts else 0
            sel = cols3[i % 3].selectbox(lab, opts, index=default, key=f"cm_{k}")
            cm[k] = None if sel == "(none)" else sel
    if not cm["emp_id"]:
        st.error("Select the Emp ID column of the master file.")
        return
    lookup = build_lookup(master, cm)

    t1, t2 = st.tabs(["📊 Consolidated mail (Manager + HOD)", "✉️ Employee mail (Emp + Manager + HOD)"])
    with t2:
        employee_mail_tab(res, lookup, report_date, min_hours, signature, smtp_cfg, smtp_user, from_addr)
    with t1:
        consolidated_tab(res, lookup, report_date, min_hours, method, signature, smtp_cfg, smtp_user, from_addr)


if __name__ == "__main__":
    main()

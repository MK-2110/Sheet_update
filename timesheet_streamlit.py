"""
Strover AI Timesheet Generator — Streamlit App
Run: streamlit run timesheet_streamlit.py
"""

import streamlit as st
import pandas as pd
import calendar
import json
import io
from datetime import date

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Strover Timesheet AI",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# CUSTOM CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] { font-family: 'Inter', sans-serif !important; }

/* Header gradient text */
.grad-title {
    font-size: 2rem; font-weight: 800;
    background: linear-gradient(90deg, #00B0F0, #7C3AED);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    margin-bottom: 4px;
}
.sub-title { color: #6B7FA3; font-size: 0.85rem; margin-bottom: 20px; }

/* Weekend row highlight */
.weekend-row { background: rgba(255,100,40,0.08) !important; color: #FF8C69; }

/* Metric cards */
.metric-card {
    background: rgba(0,176,240,0.08); border: 1px solid rgba(0,176,240,0.22);
    border-radius: 12px; padding: 14px 18px; text-align: center;
}
.metric-val { font-size: 1.6rem; font-weight: 800; color: #00B0F0; }
.metric-lbl { font-size: 0.75rem; color: #6B7FA3; text-transform: uppercase; letter-spacing: .05em; }

/* Section title */
.sec-title {
    font-size: 0.72rem; font-weight: 700; color: #00B0F0;
    text-transform: uppercase; letter-spacing: .08em; margin-bottom: 12px;
}

/* Sidebar */
[data-testid="stSidebar"] { border-right: 1px solid rgba(0,176,240,0.15); }

/* Divider */
hr { border-color: rgba(0,176,240,0.15) !important; }

/* Buttons */
.stButton > button {
    border-radius: 8px !important; font-weight: 600 !important;
    transition: all .2s !important;
}
.stButton > button:hover { transform: translateY(-1px); }

/* Download button */
.stDownloadButton > button {
    background: linear-gradient(135deg, #10B981, #059669) !important;
    color: #000 !important; border: none !important;
    border-radius: 8px !important; font-weight: 700 !important;
}

/* Success / info boxes */
.stSuccess { border-radius: 8px !important; }
.stInfo    { border-radius: 8px !important; }
.stWarning { border-radius: 8px !important; }

/* Data editor */
[data-testid="stDataFrame"] { border-radius: 10px !important; overflow: hidden; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# EXCEL GENERATION  (exact Strover format)
# ─────────────────────────────────────────────────────────────────────────────
C_HBG = "00B0F0"; C_HFG = "000000"; C_W = "FFFFFF"
C_SBG = "99CCFF"; C_BDR = "000000"

def _f(c): return PatternFill(fill_type="solid", fgColor=c)
def _b():
    s = Side(style="thin", color=C_BDR)
    return Border(left=s, right=s, top=s, bottom=s)
def _fn(bold=False, color="000000", sz=10):
    return Font(name="Calibri", bold=bold, color=color, size=sz)
def _al(h="left"):
    return Alignment(horizontal=h, vertical="center", wrap_text=True)

def sc(cell, bg=C_W, fg="000000", bold=False, h="left", sz=10):
    cell.fill = _f(bg); cell.font = _fn(bold, fg, sz)
    cell.alignment = _al(h); cell.border = _b()

def ms(ws, rng, val, bg=C_W, fg="000000", bold=False, h="left", sz=10, nobdr=False):
    ws.merge_cells(rng); c = ws[rng.split(":")[0]]; c.value = val
    sc(c, bg, fg, bold, h, sz)
    if nobdr: c.border = Border()

def make_excel(params: dict, rows: list) -> bytes:
    wb = openpyxl.Workbook(); ws = wb.active
    mn  = params["month_name"]; yr = params["year"]; ld = params["last_day"]
    ws.title = f"{mn} {yr}"
    ws.column_dimensions["B"].width = 14; ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 11; ws.column_dimensions["E"].width = 50
    ws.column_dimensions["F"].width = 90

    info = [
        ("Client",        params.get("client", "")),
        ("Project",       params.get("project", "")),
        ("Resource Name", params.get("name", "")),
        ("Role",          params.get("role", "")),
        ("Duration",      f"01 {mn} - {ld} {mn} {yr}"),
    ]
    for r, (lbl, val) in enumerate(info, 1):
        ws.row_dimensions[r].height = 15
        sc(ws.cell(row=r, column=2, value=lbl), bold=True)
        ms(ws, f"C{r}:F{r}", val)

    ws.row_dimensions[6].height = 8
    ws.row_dimensions[7].height = 18
    ms(ws, "B7:C7", "Date", C_HBG, C_HFG, True, "center")
    for c2, h in (("D", "Hours"), ("E", "Work Details"), ("F", "Comments")):
        cell = ws[c2 + "7"]; cell.value = h
        sc(cell, C_HBG, C_HFG, True, "center")
    ws.row_dimensions[8].height = 15
    for c2, h in (("B", "Day"), ("C", "Date")):
        cell = ws[c2 + "8"]; cell.value = h
        sc(cell, C_HBG, C_HFG, True, "center")
    for c2 in ("D", "E", "F"):
        ws[c2 + "8"].fill = _f(C_HBG); ws[c2 + "8"].border = _b()

    DS = 9
    for i, row in enumerate(rows):
        r = DS + i; wk = row["is_weekend"]
        ws.row_dimensions[r].height = 15 if wk else (48 if row.get("details") else 15)
        fg = "808080" if wk else "000000"
        for ci, val in enumerate(
            [row["day"], row["date"], row.get("hours", ""),
             row.get("details", ""), row.get("comments", "")], 2):
            sc(ws.cell(row=r, column=ci, value=val),
               fg=fg, h="center" if ci in (2, 3, 4) else "left")

    ss = DS + len(rows)
    for i, (lbl, val, bg, bold) in enumerate([
        (f"Total Working Days = {params.get('work_days', 22)}", "", C_SBG, True),
        ("Sick Leave",    params.get("sick_leave", "0"),    C_W, True),
        ("Annual Leave",  params.get("annual_leave", "0"),  C_W, True),
        ("Private Leave", params.get("private_leave", "0"), C_W, True),
        ("Public Holiday",params.get("public_holidays","0"),C_W, True),
    ]):
        r = ss + i; ws.row_dimensions[r].height = 15
        if lbl.startswith("Total"):
            ms(ws, f"B{r}:C{r}", lbl, bg, bold=bold)
        else:
            sc(ws.cell(row=r, column=2, value=lbl), bg, bold=bold)
            sc(ws.cell(row=r, column=3, value=val), bg, bold=bold, h="center")

    sg = ss + 7
    for off, (rl, nm) in enumerate([
        ("Prepared by",  params.get("name", "")),
        ("Approved by",  "................................"),
    ]):
        rr = sg + (off * 4); ws.row_dimensions[rr].height = 15
        c = ws.cell(row=rr, column=2, value=rl)
        c.font = _fn(bold=True); c.alignment = _al()
        ws.row_dimensions[rr + 2].height = 15
        ms(ws, f"C{rr+2}:D{rr+2}", "_________________________", h="center", nobdr=True)
        ws.row_dimensions[rr + 3].height = 15
        ms(ws, f"C{rr+3}:D{rr+3}", f"({nm})", h="center", nobdr=True)

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf.getvalue()

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────
MONTHS_LIST = list(calendar.month_name)[1:]
DAY_NAMES   = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]

APRIL_2026 = {
    "1/4/2026":  ("6",   "Dashboard API Development & Data Aggregation",
                  "Dashboard API Development & Data Aggregation",
                  "Implemented unified dashboard summary API integrating AWS (Security Hub, Config, CloudTrail) and DB data. Developed aggregation logic to compute risk, compliance, and drift scores for dashboard."),
    "2/4/2026":  ("6.5", "Dashboard Integration & Data Validation",
                  "Dashboard Integration & Data Validation",
                  "Integrated dashboard summary API with UI and validated real-time data updates including drift detection and security exposure. Participated in standup and coordinated with frontend for data mapping."),
    "6/4/2026":  ("6",   "Backend Routing, Sync & Architecture Understanding",
                  "Backend Routing, Sync & Architecture Understanding",
                  "Updated API routing in main.py and ensured data synchronization across modules. Understood backend architecture flow and participated in standup discussion."),
    "7/4/2026":  ("5.5", "Backend Feature Implementation",
                  "Backend Feature Implementation",
                  "Worked on backend feature implementation and aligned logic with existing architecture. Attended standup and collaborated on task execution."),
    "8/4/2026":  ("6",   "Dashboard Debugging & API Performance Analysis",
                  "Dashboard Debugging & API Performance Analysis",
                  "Debugged dashboard static data issues and validated backend responses. Investigated 503 timeout issues in API and analyzed performance bottlenecks."),
    "9/4/2026":  ("6.5", "Critical Risk Logic Implementation & Optimization",
                  "Critical Risk Logic Implementation & Optimization",
                  "Implemented risk normalization, priority scoring, and structured API response for critical risk dashboard. Attended standup and optimized backend response handling."),
    "10/4/2026": ("5.5", "Dashboard Enhancement & Git Issue Debugging",
                  "Dashboard Enhancement & Git Issue Debugging",
                  "Enhanced AWS account section with region labeling and UI improvements. Investigated Git authentication issues and analyzed access/token errors during code push."),
    "13/4/2026": ("6.5", "SOC2 API Development & Backend Logic",
                  "SOC2 API Development & Backend Logic",
                  "Developed SOC2 APIs including summary, domains, control gaps, and evidence health. Implemented scoring logic and AWS data mapping, and attended standup discussion."),
}

def build_df(year: int, month: int) -> pd.DataFrame:
    ld = calendar.monthrange(year, month)[1]
    rows = []
    for d in range(1, ld + 1):
        dt  = date(year, month, d)
        dow = dt.weekday()
        wk  = dow >= 5
        ds  = f"{d}/{month}/{year}"
        pref = APRIL_2026.get(ds, ("", "", "", "")) if (year == 2026 and month == 4) else ("", "", "", "")
        rows.append({
            "Day":            DAY_NAMES[dow],
            "Date":           ds,
            "Weekend":        wk,
            "Hours":          pref[0],
            "Brief Work Done": pref[1],
            "Work Details":   pref[2],
            "Comments":       pref[3],
        })
    return pd.DataFrame(rows)

import os
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# ── AI Providers ──────────────────────────────────────────────────────────────
PROVIDERS = {
    "🟢 Groq (Free — Recommended)": {
        "url":     "https://api.groq.com/openai/v1",
        "models":  ["llama-3.3-70b-versatile", "llama-3.1-8b-instant", "mixtral-8x7b-32768"],
        "key_env": "GROQ_API_KEY",
        "note":    "100% Free · No card needed · Very fast",
    },
    "🔵 Gemini (Free — Google)": {
        "url":     "gemini",
        "models":  ["gemini-1.5-flash", "gemini-1.5-pro", "gemini-1.0-pro"],
        "key_env": "GEMINI_API_KEY",
        "note":    "Free tier · 1500 req/day",
    },
    "⚫ Grok (xAI)": {
        "url":     "https://api.x.ai/v1",
        "models":  ["grok-beta", "grok-vision-beta"],
        "key_env": "XAI_API_KEY",
        "note":    "Free credits on signup",
    },
    "🟡 OpenAI": {
        "url":     None,
        "models":  ["gpt-4o-mini", "gpt-4o", "gpt-3.5-turbo"],
        "key_env": "OPENAI_API_KEY",
        "note":    "Paid (very cheap)",
    },
}

def _llm(provider_cfg: dict, model_name: str, api_key: str, messages: list) -> str:
    url = provider_cfg["url"]
    if url == "gemini":
        import google.generativeai as genai
        genai.configure(api_key=api_key)
        m = genai.GenerativeModel(model_name)
        txt = m.generate_content(" ".join(x["content"] for x in messages)).text.strip()
    else:
        from openai import OpenAI
        client = OpenAI(api_key=api_key, base_url=url) if url else OpenAI(api_key=api_key)
        resp = client.chat.completions.create(
            model=model_name, messages=messages,
            temperature=0.3, max_tokens=400)
        txt = resp.choices[0].message.content.strip()
    if "```" in txt:
        txt = txt.split("```")[1]
        if txt.startswith("json"): txt = txt[4:]
    return txt.strip()

def call_ai(pcfg: dict, model_name: str, api_key: str, entries: list, role: str, project: str) -> list:
    results = []
    for e in entries:
        brief = e.get("brief", "").strip()
        if not brief:
            results.append({"work_details": "", "comments": ""}); continue
        msgs = [
            {"role": "system", "content": "Professional timesheet assistant. Return ONLY valid JSON."},
            {"role": "user",   "content": (
                f"Role: {role} | Project: {project} | Hours: {e.get('hours','')}\n"
                f'Brief: "{brief}"\n'
                f'JSON: {{"work_details":"concise title max 60 chars","comments":"1-2 professional sentences max 200 chars"}}'
            )},
        ]
        results.append(json.loads(_llm(pcfg, model_name, api_key, msgs)))
    return results

def call_ai_parse(pcfg: dict, model_name: str, api_key: str, prompt_text: str, month: int, year: int) -> list:
    msgs = [
        {"role": "system", "content": "Timesheet parser. Return ONLY a valid JSON array."},
        {"role": "user",   "content": (
            f"Parse work entries for {calendar.month_name[month]} {year}.\n"
            f'Text: "{prompt_text}"\n'
            f'Return: [{{"date":"day/{month}/{year}","hours":"number","brief":"description"}}]\n'
            f"Include only days with actual work mentioned."
        )},
    ]
    return json.loads(_llm(pcfg, model_name, api_key, msgs))

# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown('<div class="grad-title">📊 Strover</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">AI Timesheet Generator</div>', unsafe_allow_html=True)
    st.divider()

    st.markdown('<div class="sec-title">🤖 AI Settings</div>', unsafe_allow_html=True)
    provider_name = st.selectbox("AI Provider", list(PROVIDERS.keys()), index=0)
    pcfg = PROVIDERS[provider_name]
    model_name = st.selectbox("AI Model", pcfg["models"], index=0)
    
    st.caption(f"✦ {pcfg['note']}")
    # Try to get API key from st.secrets (Cloud) first, then os.getenv (Local)
    key_name = pcfg["key_env"]
    api_key = st.secrets.get(key_name) or os.getenv(key_name)
    
    if api_key:
        st.success(f"{key_name} detected ✅", icon="✅")
    else:
        st.error(f"Missing {key_name}. Add it to Secrets (Cloud) or .env (Local).", icon="⚠️")

    st.divider()
    st.markdown('<div class="sec-title">👤 Employee Info</div>', unsafe_allow_html=True)
    emp_name    = st.text_input("Name",    value="MITHUN KUMAR N")
    emp_role    = st.text_input("Role",    value="Backend Developer")
    emp_client  = st.text_input("Client",  value="Strover AI Labs Pvt Ltd")
    emp_project = st.text_input("Project", value="Halo")

    st.divider()
    st.markdown('<div class="sec-title">📋 Leave Summary</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    sick_leave     = c1.number_input("Sick",     min_value=0, value=0)
    annual_leave   = c2.number_input("Annual",   min_value=0, value=0)
    private_leave  = c1.number_input("Private",  min_value=0, value=0)
    public_holiday = c2.number_input("Holiday",  min_value=0, value=0)

# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
st.markdown('<div class="grad-title">Strover AI Timesheet Generator</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">Fill your work daily · Enhance with AI · Download Excel in the exact Strover format</div>', unsafe_allow_html=True)

# Month / Year selector
col1, col2, col3 = st.columns([2, 1, 2])
with col1:
    month_name = st.selectbox("Month", MONTHS_LIST, index=3)
    month = MONTHS_LIST.index(month_name) + 1
with col2:
    year = st.number_input("Year", min_value=2020, max_value=2035, value=2026)
with col3:
    st.write(""); st.write("")  # spacer
    gen_btn = st.button("📅  Generate Calendar", use_container_width=True, type="primary")

if gen_btn:
    st.session_state["df"]    = build_df(year, month)
    st.session_state["month"] = month
    st.session_state["year"]  = year

# ─────────────────────────────────────────────────────────────────────────────
# SHOW TABLE + ACTIONS (only after calendar generated)
# ─────────────────────────────────────────────────────────────────────────────
if "df" in st.session_state:
    df    = st.session_state["df"]
    month = st.session_state["month"]
    year  = st.session_state["year"]
    mn    = calendar.month_name[month]

    st.divider()

    # ── Quick Prompt ───────────────────────────────────────────────────────
    with st.expander("⚡ Quick Prompt — describe your work in plain language (AI parses it)", expanded=False):
        st.markdown(
            "**Example:** *Wednesday 1st – dashboard APIs 6 hrs. Thursday – UI integration 6.5 hrs. "
            "Monday 6th – backend routing 6 hrs...*"
        )
        prompt_txt = st.text_area("Your work description", height=120,
                                   placeholder="Paste or type what you worked on each day...")
        if st.button("🧠  Parse & Auto-Fill Table with AI", type="primary"):
            if not api_key:
                st.error(f"⚠️ Add {pcfg['key_env']} to your .env file.")
            elif not prompt_txt.strip():
                st.warning("Please enter your work description.")
            else:
                with st.spinner(f"Parsing with {model_name}..."):
                    try:
                        parsed = call_ai_parse(pcfg, model_name, api_key, prompt_txt, month, year)
                        filled = 0
                        for e in parsed:
                            mask = df["Date"] == e["date"]
                            if not mask.any() or df.loc[mask, "Weekend"].values[0]:
                                continue
                            if e.get("hours"):
                                df.loc[mask, "Hours"] = str(e["hours"])
                            if e.get("brief"):
                                df.loc[mask, "Brief Work Done"] = e["brief"]
                            filled += 1
                        st.session_state["df"] = df
                        st.success(f"✅ Filled {filled} entries! Review the table below.")
                        st.rerun()
                    except Exception as ex:
                        st.error(f"AI parse error: {ex}")

    st.divider()

    # ── Stats ──────────────────────────────────────────────────────────────
    work_df   = df[~df["Weekend"]]
    try:
        total_hrs = sum(float(h) for h in work_df["Hours"] if str(h).strip() not in ("", "nan", "None", "0"))
    except (ValueError, TypeError):
        total_hrs = 0.0
    filled_n  = sum(1 for h in work_df["Hours"] if str(h).strip() not in ("", "0", "nan") and float(h) > 0)
    work_days = len(work_df)

    m1, m2, m3, m4 = st.columns(4)
    m1.markdown(f'<div class="metric-card"><div class="metric-val">{work_days}</div><div class="metric-lbl">Work Days</div></div>', unsafe_allow_html=True)
    m2.markdown(f'<div class="metric-card"><div class="metric-val">{total_hrs}</div><div class="metric-lbl">Hours Logged</div></div>', unsafe_allow_html=True)
    m3.markdown(f'<div class="metric-card"><div class="metric-val">{filled_n}</div><div class="metric-lbl">Entries Filled</div></div>', unsafe_allow_html=True)
    m4.markdown(f'<div class="metric-card"><div class="metric-val">{mn[:3]} {year}</div><div class="metric-lbl">Period</div></div>', unsafe_allow_html=True)

    st.write("")

    # ── Data Editor ────────────────────────────────────────────────────────
    st.markdown(f'<div class="sec-title">📅 {mn} {year} — Click any cell to edit</div>', unsafe_allow_html=True)
    st.caption("🌴 Weekend rows are highlighted — leave them empty. Weekday rows: fill Hours + Brief Work Done, then click **Enhance with AI**.")

    edited_df = st.data_editor(
        df,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        column_config={
            "Day":    st.column_config.TextColumn("Day",    disabled=True, width="small"),
            "Date":   st.column_config.TextColumn("Date",   disabled=True, width="small"),
            "Weekend":st.column_config.CheckboxColumn("🌴", disabled=True, width="small"),
            "Hours":  st.column_config.TextColumn("Hours",  width="small",
                          help="Enter hours worked (e.g. 6, 6.5)"),
            "Brief Work Done": st.column_config.TextColumn("Brief Work Done", width="medium",
                          help="Short description of what you did"),
            "Work Details":    st.column_config.TextColumn("Work Details (AI)", width="medium",
                          help="Professional title — filled by AI or manually"),
            "Comments":        st.column_config.TextColumn("Comments (AI)", width="large",
                          help="Professional description — filled by AI or manually"),
        },
        key="editor",
    )
    # Sync edits back to session state
    st.session_state["df"] = edited_df

    st.divider()

    # ── Action Buttons ─────────────────────────────────────────────────────
    btn1, btn2, btn3 = st.columns([1.5, 1.5, 4])

    with btn1:
        if st.button("🤖  Enhance All with AI", use_container_width=True, type="primary"):
            if not api_key:
                st.error(f"⚠️ Add {pcfg['key_env']} to your .env file.")
            else:
                work_rows = edited_df[~edited_df["Weekend"]]
                entries = [
                    {"date": r["Date"], "hours": r["Hours"], "brief": r["Brief Work Done"]}
                    for _, r in work_rows.iterrows()
                    if str(r["Brief Work Done"]).strip()
                ]
                if not entries:
                    st.warning("Fill in at least one **Brief Work Done** cell first.")
                else:
                    with st.spinner(f"Enhancing {len(entries)} entries with {model_name}..."):
                        try:
                            results = call_ai(pcfg, model_name, api_key, entries, emp_role, emp_project)
                            rmap = {e["date"]: r for e, r in zip(entries, results)}
                            for idx, row in edited_df.iterrows():
                                if row["Weekend"]: continue
                                res = rmap.get(row["Date"])
                                if res:
                                    if res.get("work_details"):
                                        edited_df.at[idx, "Work Details"] = res["work_details"]
                                    if res.get("comments"):
                                        edited_df.at[idx, "Comments"] = res["comments"]
                            st.session_state["df"] = edited_df
                            st.success(f"✅ Enhanced {len(entries)} entries with Gemini AI!")
                            st.rerun()
                        except Exception as ex:
                            st.error(f"AI error: {ex}")

    with btn2:
        # Build Excel for download
        df_now = st.session_state["df"]
        ld     = calendar.monthrange(year, month)[1]
        rows_for_excel = []
        for _, row in df_now.iterrows():
            wk = bool(row["Weekend"])
            rows_for_excel.append({
                "day":      row["Day"],
                "date":     row["Date"],
                "hours":    "" if wk else str(row["Hours"]),
                "details":  "" if wk else str(row["Work Details"]),
                "comments": "" if wk else str(row["Comments"]),
                "is_weekend": wk,
            })
        params = {
            "month_name":     mn,
            "year":           year,
            "last_day":       ld,
            "name":           emp_name,
            "role":           emp_role,
            "client":         emp_client,
            "project":        emp_project,
            "work_days":      work_days,
            "sick_leave":     str(sick_leave),
            "annual_leave":   str(annual_leave),
            "private_leave":  str(private_leave),
            "public_holidays":str(public_holiday),
        }
        xlsx_bytes = make_excel(params, rows_for_excel)
        fname = f"Strover_Timesheet_{mn[:3]}{str(year)[2:]}_{emp_name.replace(' ','_')}.xlsx"

        st.download_button(
            label="📥  Download Excel",
            data=xlsx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

else:
    # Empty state
    st.write("")
    st.markdown("""
    <div style="text-align:center;padding:60px 0;color:#6B7FA3">
        <div style="font-size:3rem;margin-bottom:16px">📊</div>
        <div style="font-size:1.1rem;font-weight:600;margin-bottom:8px;color:#E2E8F0">
            Select a Month & Year, then click <strong>Generate Calendar</strong>
        </div>
        <div style="font-size:0.9rem">
            Your timesheet table will appear here with all days pre-loaded.<br>
            Fill in your work, enhance with AI, and download as Excel.
        </div>
    </div>
    """, unsafe_allow_html=True)

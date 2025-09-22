# app.py
# Python 3.11+
# pip install streamlit requests pandas matplotlib python-dateutil reportlab openpyxl

import os
import io
import json
import tempfile
import pathlib
from typing import Dict, List, Any, Optional

import requests
import pandas as pd
import streamlit as st

# -------------------------------
# Page setup
# -------------------------------
st.set_page_config(page_title="Fractal Enterprise Insights", layout="wide")

DEFAULT_SERVER_BASE = os.getenv("FRACTAL_TOOLS_BASE", "http://localhost:7070")
DEFAULT_BEARER = os.getenv("FRACTAL_TOOLS_TOKEN", "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJzdWIiOiJhZG1pbkBleGFtcGxlLmNvbSIsImlzcyI6Im1jcGdhdGV3YXkiLCJhdWQiOiJtY3BnYXRld2F5LWFwaSIsImlhdCI6MTc1ODQ3MTg1MywianRpIjoiYmVlZmQ2MzItZWM1OS00NDU1LWE4N2UtNDAzNGE0MjE2ZTcxIiwidXNlciI6eyJlbWFpbCI6ImFkbWluQGV4YW1wbGUuY29tIiwiZnVsbF9uYW1lIjoiQVBJIFRva2VuIFVzZXIiLCJpc19hZG1pbiI6dHJ1ZSwiYXV0aF9wcm92aWRlciI6ImFwaV90b2tlbiJ9LCJ0ZWFtcyI6W10sIm5hbWVzcGFjZXMiOlsidXNlcjphZG1pbkBleGFtcGxlLmNvbSIsInB1YmxpYyJdLCJleHAiOjE3NTkwNzY2NTMsInNjb3BlcyI6eyJzZXJ2ZXJfaWQiOm51bGwsInBlcm1pc3Npb25zIjpbIioiXSwiaXBfcmVzdHJpY3Rpb25zIjpbXSwidGltZV9yZXN0cmljdGlvbnMiOnt9fX0.ZAVcgeOvGV07NmIz100AInsPuFy1Wwpx6E1_hOdJBKc")

# -------------------------------
# Seed inline resources (same as before)
# -------------------------------
if "resources" not in st.session_state:
    st.session_state.resources: Dict[str, str] = {
        "workday.employees.csv": """emp_id,dept,grade,location,doj,separation_date,manager_id
E001,Analytics,G5,Bangalore,2019-06-01,,M010
E002,Analytics,G4,Bangalore,2021-02-15,2024-11-30,M011
E003,Finance,G6,Mumbai,2020-08-01,,M012
""",
        "workday.leaves.csv": """emp_id,leave_type,start_date,end_date,days
E001,Annual,2025-03-10,2025-03-14,5
E002,Sick,2025-02-01,2025-02-03,3
""",
        "fms.expenses.csv": """date,cost_center,project,vendor,category,amount,currency
2025-01-08,CC1001,FS-ALPHA,Azure,Cloud,12345,USD
2025-02-12,CC1002,FS-BETA,AWS,Cloud,9876,USD
2025-03-05,CC1001,FS-ALPHA,Infosys,Consulting,5000,USD
""",
        "survey.engagement.csv": """emp_id,team,question_id,rating,comment_text,date
E001,DataScience,Q5,4,"Great mentorship, but long hours",2025-03-21
E002,Finance,Q3,2,"Poor communication from managers",2025-03-22
E003,Analytics,Q4,5,"Good career growth opportunities",2025-03-23
""",
        "policy.leave.txt": """Leave Policy

1. Annual Leave:
   - Employees are entitled to 27 days of paid annual leave per year.
   - Leave cannot be carried forward beyond December 31st.
   - Submit requests at least 2 weeks in advance.

2. Sick Leave:
   - 12 days per year.
   - Medical certificate required if >3 days.

3. Casual Leave:
   - 7 days per year, manager approval required.

4. Public Holidays:
   - 10 public holidays annually, notified each January.

5. Maternity Leave:
   - 26 weeks, as per law.

6. Paternity Leave:
   - 10 days, within 3 months of childbirth.

Note: All leave applications must be recorded in Workday HR.
"""
    }

# -------------------------------
# Sidebar — Connection (unchanged)
# -------------------------------
st.sidebar.title("Connection")
SERVER_BASE = st.sidebar.text_input(
    "HTTP Tools Server URL",
    value=DEFAULT_SERVER_BASE,
    help="e.g., http://localhost:7070",
    key="sidebar_server_url",
)
BEARER_TOKEN = st.sidebar.text_input(
    "Bearer Token (optional)",
    type="password",
    value=DEFAULT_BEARER,
    key="sidebar_bearer",
)

HEADERS = {
    "Accept": "application/json, text/event-stream",
    "Content-Type": "application/json",
}
if BEARER_TOKEN:
    HEADERS["Authorization"] = f"Bearer {BEARER_TOKEN}"

def ping_server() -> bool:
    try:
        r = requests.get(SERVER_BASE, timeout=3)
        return r.status_code in (200, 404)  # root may 404 and still be reachable
    except Exception:
        return False

if st.sidebar.button("Check Server", key="sidebar_ping"):
    st.session_state["server_ok"] = ping_server()

status = st.session_state.get("server_ok", None)
st.sidebar.markdown(
    "✅ **Server reachable**" if status else ("⚠️ Click *Check Server*" if status is None else "❌ **Cannot reach server**")
)
st.sidebar.markdown("---")
st.sidebar.caption("Run the server: `uvicorn app:app --host 0.0.0.0 --port 7070`")

# -------------------------------
# Helpers: temp files & HTTP calls
# -------------------------------
TMP_ROOT = pathlib.Path(tempfile.gettempdir()) / "fractal_inline_resources"
TMP_ROOT.mkdir(exist_ok=True, parents=True)

def write_temp_text(name: str, content: str, suffix: str) -> str:
    safe = name.replace("/", "_").replace("\\", "_")
    p = TMP_ROOT / f"{safe}{suffix}"
    p.write_text(content, encoding="utf-8")
    return str(p.resolve())

def write_temp_csv(name: str, content: str) -> str:
    return write_temp_text(name, content, ".csv")

def write_temp_txt(name: str, content: str) -> str:
    return write_temp_text(name, content, ".txt")

def csv_to_xlsx_path(name: str, content: str) -> str:
    """Convert inline CSV text to temporary .xlsx for servers that call read_excel."""
    df = pd.read_csv(io.StringIO(content))
    safe = name.replace("/", "_").replace("\\", "_")
    xlsx_path = TMP_ROOT / f"{safe}.xlsx"
    df.to_excel(xlsx_path, index=False)
    return str(xlsx_path.resolve())

def ensure_pdf_path_from_text(name: str, content: str) -> str:
    """Convert text to a PDF (policy tool); fallback to .txt if reportlab missing."""
    try:
        from reportlab.lib.pagesizes import LETTER
        from reportlab.pdfgen import canvas
        safe = name.replace("/", "_").replace("\\", "_")
        pdf_path = TMP_ROOT / f"{safe}.pdf"
        c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
        w, h = LETTER
        c.setFont("Helvetica-Bold", 14)
        c.drawString(72, h - 72, "Inline Policy (Generated)")
        c.setFont("Helvetica", 10)
        t = c.beginText(72, h - 100)
        for line in content.splitlines():
            t.textLine(line[:110])
        c.drawText(t)
        c.showPage()
        c.save()
        return str(pdf_path.resolve())
    except Exception:
        return write_temp_txt(name, content)

def post_tool(path: str, payload: dict) -> dict:
    url = SERVER_BASE.rstrip("/") + path
    r = requests.post(url, headers=HEADERS, data=json.dumps(payload), timeout=90)
    if r.status_code >= 400:
        raise RuntimeError(f"{r.status_code}: {r.text}")
    try:
        return r.json()
    except Exception:
        return {"raw": r.text}

# -------------------------------
# Tool→Prompt auto-pipe storage
# -------------------------------
if "latest_tool_outputs" not in st.session_state:
    st.session_state.latest_tool_outputs = {}  # tool_name -> dict

def remember_tool_output(tool_name: str, data: dict):
    st.session_state.latest_tool_outputs[tool_name] = data or {}

# -------------------------------
# Main layout (same structure)
# -------------------------------
st.title("Fractal Enterprise Insights")
st.caption("Resources (top) → Prompts (middle) → Tools (bottom)")

# =======================================
# 1) RESOURCES (read-only) + dropdown preview
# =======================================
st.header("Resources")

res_names = list(st.session_state.resources.keys())
if res_names:
    st.markdown("**Available Resources**")
    df_res = pd.DataFrame({
        "name": res_names,
        "preview": [v.strip().splitlines()[0][:80] + ("..." if len(v.strip().splitlines()) > 1 else "")
                    for v in st.session_state.resources.values()]
    })
    st.dataframe(df_res, use_container_width=True)

    st.markdown("**Preview Full Content**")
    selected_res = st.selectbox("Choose a resource to view", res_names, index=0, key="res_picker")
    st.code(st.session_state.resources[selected_res], language="")
else:
    st.info("No resources available.")

def path_for(name: str) -> str:
    """Write inline content to a temp file with appropriate extension and return path."""
    if name.endswith(".csv"):
        return write_temp_csv(name, st.session_state.resources[name])
    elif name.endswith(".txt"):
        return write_temp_txt(name, st.session_state.resources[name])
    else:
        # default .txt
        return write_temp_txt(name, st.session_state.resources[name])

# =======================================
# 2) PROMPTS (same UI, but auto-filled)
# =======================================
st.header("Prompts")

# ——— helper getters for auto-filled defaults
def get_hr_prompt_defaults():
    data = st.session_state.latest_tool_outputs.get("fractal.workday.hr_insights.v1", {})
    kpis = data.get("kpis", [])
    breakdowns = data.get("leave_breakdown", [])
    return (json.dumps(kpis, indent=2), json.dumps(breakdowns, indent=2))

def get_fin_prompt_defaults():
    data = st.session_state.latest_tool_outputs.get("fractal.fms.spend_tracker.v1", {})
    summary = data.get("summary", [])
    anomalies = data.get("anomalies", [])
    notes = st.session_state.get("fin.risk_notes", "")
    return (json.dumps(summary, indent=2), json.dumps(anomalies, indent=2), notes)

def get_svy_prompt_defaults():
    data = st.session_state.latest_tool_outputs.get("fractal.survey.insights.v1", {})
    sent = data.get("sentiment_distribution", {})
    pos = data.get("top_positives", [])
    neg = data.get("top_concerns", [])
    themes = data.get("themes", [])
    return (json.dumps(sent, indent=2), json.dumps(pos, indent=2), json.dumps(neg, indent=2), json.dumps(themes, indent=2))

def get_pol_prompt_defaults():
    data = st.session_state.latest_tool_outputs.get("fractal.policy.qa.v1", {})
    q = st.session_state.get("pol.last_question", "How many annual leaves do I get?")
    ans = data.get("answer", "")
    cits = data.get("citations", [])
    return (q, ans, json.dumps(cits, indent=2))

tab_hr, tab_fin, tab_svy, tab_pol = st.tabs(["HR Exec Brief", "Finance Exec Brief", "Survey Brief", "Policy Explainer"])

with tab_hr:
    st.subheader("HR Executive Brief")
    style = st.selectbox("Style", ["bullet", "narrative"], index=0, key="hr_style")
    timeframe_label = st.text_input("Timeframe Label", value="Last 12 Months", key="hr_timeframe")

    def_kpis, def_breaks = get_hr_prompt_defaults()
    kpis_json = st.text_area("KPIs (auto-filled; editable)", height=140, value=def_kpis, key="hr_kpis_json")
    breakdowns_json = st.text_area("Breakdowns (auto-filled; editable)", height=120, value=def_breaks, key="hr_breakdowns_json")

    if st.button("Generate HR Brief", key="hr_generate"):
        try:
            kpis = json.loads(kpis_json) if kpis_json.strip() else []
            if style == "bullet":
                lines = []
                for k in kpis:
                    title = (k.get("name") or "").replace("_", " ").title()
                    val = k.get("value")
                    unit = k.get("unit", "")
                    lines.append(f"- **{title}**: {val}{unit}")
                st.markdown(f"**HR Executive Brief — {timeframe_label}**\n\n" + ("\n".join(lines) if lines else "No KPIs."))
            else:
                parts = [f"{(k.get('name') or '').replace('_',' ')} {k.get('value')}{k.get('unit','')}" for k in kpis]
                st.write(f"Over {timeframe_label}, key HR indicators are: " + (", ".join(parts) + "." if parts else "No KPIs."))
        except Exception as e:
            st.error(f"Invalid JSON: {e}")

with tab_fin:
    st.subheader("Finance Executive Brief")
    def_sum, def_anom, def_notes = get_fin_prompt_defaults()
    summary_json = st.text_area("Summary (auto-filled; editable)", height=140, value=def_sum, key="fin_summary_json")
    anomalies_json = st.text_area("Anomalies (auto-filled; editable)", height=140, value=def_anom, key="fin_anomalies_json")
    risk_notes = st.text_area("Risk Notes (optional)", height=80, value=def_notes, key="fin_risk_notes")

    if st.button("Generate Finance Brief", key="fin_generate"):
        try:
            summary = json.loads(summary_json) if summary_json.strip() else []
            anomalies = json.loads(anomalies_json) if anomalies_json.strip() else []
            st.markdown("**Finance Executive Brief**")
            if summary:
                st.write("**Top groups:**")
                for grp in summary:
                    gname = grp.get("group", "")
                    st.write(f"- Group: `{gname}` — rows: {len(grp.get('table', []))}")
            if anomalies:
                st.write("**Anomalies:**")
                for a in anomalies[:5]:
                    st.write(f"- {a.get('bucket')}: amount {a.get('amount')} (z={a.get('zscore')}) — {a.get('reason')}")
            if risk_notes:
                st.info(f"Risk notes: {risk_notes}")
            if not summary and not anomalies and not risk_notes:
                st.write("No content provided.")
        except Exception as e:
            st.error(f"Invalid JSON: {e}")

with tab_svy:
    st.subheader("Survey Insights Brief")
    def_sent, def_pos, def_neg, def_themes = get_svy_prompt_defaults()
    sentiment_json = st.text_area("Sentiment Distribution (auto-filled; editable)", height=100, value=def_sent, key="svy_sent_json")
    positives_json = st.text_area("Top Positives (auto-filled; editable)", height=100, value=def_pos, key="svy_pos_json")
    concerns_json = st.text_area("Top Concerns (auto-filled; editable)", height=100, value=def_neg, key="svy_neg_json")
    themes_json = st.text_area("Themes (auto-filled; editable)", height=100, value=def_themes, key="svy_themes_json")

    if st.button("Generate Survey Brief", key="svy_generate"):
        try:
            sent = json.loads(sentiment_json) if sentiment_json.strip() else {}
            pos = json.loads(positives_json) if positives_json.strip() else []
            neg = json.loads(concerns_json) if concerns_json.strip() else []
            themes = json.loads(themes_json) if themes_json.strip() else []
            st.markdown("**Survey Insights — Leadership Summary**")
            if sent:
                st.write(f"Sentiment → Positive: {sent.get('pos','?')}%, Neutral: {sent.get('neu','?')}%, Negative: {sent.get('neg','?')}%")
            if pos: st.write("Top positives: " + "; ".join(pos[:5]))
            if neg: st.write("Top concerns: " + "; ".join(neg[:5]))
            if themes: st.write("Themes: " + ", ".join([t.get('theme','') for t in themes][:8]))
            if not (sent or pos or neg or themes):
                st.write("No content provided.")
        except Exception as e:
            st.error(f"Invalid JSON: {e}")

with tab_pol:
    st.subheader("Policy Explainer")
    def_q, def_ans, def_cits = get_pol_prompt_defaults()
    q = st.text_input("Question", value=def_q, key="pol_expl_q")
    ans = st.text_area("Answer (auto-filled; editable)", height=120, value=def_ans, key="pol_expl_ans")
    cits_json = st.text_area("Citations (auto-filled; editable)", height=120, value=def_cits, key="pol_expl_cits")
    audience = st.selectbox("Audience", ["employee", "manager"], index=0, key="pol_expl_aud")

    if st.button("Generate Policy Explainer", key="pol_expl_generate"):
        try:
            cits = json.loads(cits_json) if cits_json.strip() else []
            cite_line = ""
            if cits:
                first = cits[0]
                cite_line = f"(Ref: {first.get('doc','')}, p.{first.get('page','?')})"
            st.markdown(f"**Policy Answer for {audience.title()}**\n\n{ans}\n\n{cite_line}".strip())
        except Exception as e:
            st.error(f"Invalid JSON: {e}")

# =======================================
# 3) TOOLS (same tabs, now auto-pipe to prompts)
# =======================================
st.header("Tools")

tab_t1, tab_t2, tab_t3, tab_t4 = st.tabs(
    ["Workday HR Insights", "FMS Spend Tracker", "Survey Insights", "Policy Q&A"]
)

def hr_run(emp_name: str, leaves_name: Optional[str], period: str, metrics: List[str], filters: Dict[str, str]) -> dict:
    payload = {
        "employees_csv": path_for(emp_name),
        "period": period,
        "metrics": metrics,
        "filters": {k: v for k, v in filters.items() if v},
    }
    if leaves_name and leaves_name != "(none)":
        payload["leaves_csv"] = path_for(leaves_name)
    return post_tool("/tools/hr_insights", payload)

with tab_t1:
    st.subheader("fractal.workday.hr_insights.v1")
    emp_default = res_names.index("workday.employees.csv") if "workday.employees.csv" in res_names else 0
    emp_res = st.selectbox("Employees CSV", res_names, index=emp_default, key="t1_emp_sel")

    leaves_choices = ["(none)"] + res_names
    leaves_default = leaves_choices.index("workday.leaves.csv") if "workday.leaves.csv" in leaves_choices else 0
    leaves_res = st.selectbox("Leaves CSV (optional)", leaves_choices, index=leaves_default, key="t1_leaves_sel")

    ccol1, ccol2 = st.columns([1,1])
    with ccol1:
        period = st.selectbox("Period", ["LAST_12M", "YTD", "QTD"], index=0, key="t1_period")
    with ccol2:
        metrics = st.multiselect("Metrics", ["attrition_rate","avg_tenure","leave_days_per_emp","span_of_control"],
                                 default=["attrition_rate","avg_tenure"], key="t1_metrics")

    c1, c2, c3 = st.columns(3)
    with c1: dept = st.text_input("Filter dept", value="", key="t1_dept")
    with c2: location = st.text_input("Filter location", value="", key="t1_loc")
    with c3: grade = st.text_input("Filter grade", value="", key="t1_grade")

    if st.button("Run HR Insights", key="t1_run"):
        try:
            data = hr_run(emp_res, leaves_res, period, metrics, {"dept": dept, "location": location, "grade": grade})
            st.json(data)
            if "kpis" in data and data["kpis"]:
                st.markdown("**KPIs**")
                st.dataframe(pd.DataFrame(data["kpis"]))
            # Auto-pipe to HR prompt
            st.session_state.latest_tool_outputs["fractal.workday.hr_insights.v1"] = data or {}
            st.success("Copied results to HR Executive Brief prompt.")
        except Exception as e:
            st.error(str(e))

def fms_run(expenses_name: str, granularity: str, group_by: List[str], date_start: Optional[str], date_end: Optional[str], anomaly: bool, sensitivity: float) -> dict:
    # Convert CSV text → XLSX file because server uses read_excel
    xlsx_path = csv_to_xlsx_path(expenses_name, st.session_state.resources[expenses_name])
    payload = {
        "expenses_xlsx": xlsx_path,
        "granularity": granularity,
        "group_by": group_by,
        "anomaly_detection": {"enabled": anomaly, "method": "zscore", "sensitivity": float(sensitivity)},
    }
    if date_start: payload["date_start"] = date_start
    if date_end: payload["date_end"] = date_end
    return post_tool("/tools/spend_tracker", payload)

with tab_t2:
    st.subheader("fractal.fms.spend_tracker.v1")
    exp_default = res_names.index("fms.expenses.csv") if "fms.expenses.csv" in res_names else 0
    exp_res = st.selectbox("Expenses (inline CSV)", res_names, index=exp_default, key="t2_exp_sel")
    gran = st.selectbox("Granularity", ["month","quarter"], index=0, key="t2_gran")
    col1, col2 = st.columns(2)
    with col1: date_start = st.text_input("Start date (YYYY-MM-DD)", value="", key="t2_start")
    with col2: date_end = st.text_input("End date (YYYY-MM-DD)", value="", key="t2_end")
    group_by = st.multiselect("Group by", ["cost_center","vendor","category"], default=["category"], key="t2_groupby")
    anomaly = st.checkbox("Enable anomaly detection", value=True, key="t2_anom")
    sensitivity = st.slider("Z-score sensitivity", 1.5, 4.0, 2.5, 0.1, key="t2_sens")

    if st.button("Run Spend Tracker", key="t2_run"):
        try:
            data = fms_run(expenses_name=exp_res, granularity=gran, group_by=group_by,
                           date_start=date_start or None, date_end=date_end or None,
                           anomaly=anomaly, sensitivity=sensitivity)
            st.json(data)
            if "spend_over_time" in data and data["spend_over_time"]:
                st.markdown("**Spend Over Time**")
                df = pd.DataFrame(data["spend_over_time"])
                if not df.empty and "bucket" in df and "amount" in df:
                    st.line_chart(df.set_index("bucket")["amount"])
            # Auto-pipe to Finance prompt
            st.session_state.latest_tool_outputs["fractal.fms.spend_tracker.v1"] = data or {}
            st.success("Copied results to Finance Executive Brief prompt.")
        except Exception as e:
            st.error(str(e))

def survey_run(survey_name: str, min_len: int) -> dict:
    payload = {"engagement_csv": path_for(survey_name), "min_comment_len": int(min_len)}
    return post_tool("/tools/survey_insights", payload)

with tab_t3:
    st.subheader("fractal.survey.insights.v1")
    default_idx = res_names.index("survey.engagement.csv") if "survey.engagement.csv" in res_names else 0
    survey_res = st.selectbox("Engagement Survey CSV", res_names, index=default_idx, key="t3_survey_sel")
    min_len = st.number_input("Min comment length", value=10, min_value=0, step=1, key="t3_minlen")

    if st.button("Run Survey Insights", key="t3_run"):
        try:
            data = survey_run(survey_res, int(min_len))
            st.json(data)
            if "sentiment_distribution" in data:
                sd = data["sentiment_distribution"]
                sdf = pd.DataFrame({"sentiment": list(sd.keys()), "pct": list(sd.values())}).set_index("sentiment")
                st.bar_chart(sdf)
            # Auto-pipe to Survey prompt
            st.session_state.latest_tool_outputs["fractal.survey.insights.v1"] = data or {}
            st.success("Copied results to Survey Brief prompt.")
        except Exception as e:
            st.error(str(e))

def policy_run(question: str, resource_names: List[str], k: int) -> dict:
    # convert txt resources to PDFs on the fly
    pdf_paths = []
    for name in resource_names:
        content = st.session_state.resources[name]
        pdf_paths.append(ensure_pdf_path_from_text(name, content))
    payload = {"question": question, "pdf_paths": pdf_paths, "k": int(k)}
    st.session_state["pol.last_question"] = question
    return post_tool("/tools/policy_qa", payload)

with tab_t4:
    st.subheader("fractal.policy.qa.v1")
    policy_question = st.text_input("Question", value="How many annual leaves do I get?", key="t4_question")
    possible_policies = [k for k in res_names if k.endswith(".txt") or k.endswith(".pdf")]
    default_sel = ["policy.leave.txt"] if "policy.leave.txt" in possible_policies else (possible_policies[:1] if possible_policies else [])
    chosen = st.multiselect("Policy resources", possible_policies, default=default_sel, key="t4_resources")
    k = st.slider("Top-K pages", 1, 5, 3, 1, key="t4_k")

    if st.button("Run Policy Q&A", key="t4_run"):
        if not chosen:
            st.warning("Select at least one policy resource.")
        else:
            try:
                data = policy_run(policy_question, chosen, int(k))
                st.json(data)
                st.markdown(f"**Answer:**\n\n{data.get('answer','')}")
                cits = data.get("citations", [])
                if cits:
                    st.markdown("**Citations:**")
                    for c in cits:
                        st.write(f"- {c.get('doc')} (page {c.get('page')}): {c.get('snippet','')[:160]}...")
                # Auto-pipe to Policy prompt
                st.session_state.latest_tool_outputs["fractal.policy.qa.v1"] = data or {}
                st.success("Copied results to Policy Explainer prompt.")
            except Exception as e:
                st.error(str(e))

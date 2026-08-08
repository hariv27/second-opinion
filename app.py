"""
Second Opinion — AI-powered job application co-pilot
----------------------------------------------------
Paste a job description (and your CV), and get back: a fit score, what
matches, what's missing, what's flagged (language requirements, visa,
experience thresholds), a verdict, and a drafted cover letter.

Every analysis is logged to a Google Sheet, so an Insights page can show
your most common skill gaps and blockers as they build up over time.

Run locally with:  streamlit run app.py
"""

import html
import io
import json
import re
from datetime import datetime

import gspread
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
from google.oauth2.service_account import Credentials
from pypdf import PdfReader
from docx import Document

# ============================================================
# CONFIG
# ============================================================
st.set_page_config(page_title="Second Opinion", page_icon="🧭", layout="wide")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]
DEFAULT_SHEET_NAME = "Job_Application_Tracker"
DEFAULT_WORKSHEET_NAME = "JD Scans"
SHEET_COLUMNS = [
    "Date", "Company", "Role", "Fit Score", "Verdict",
    "Matches", "Gaps", "Flags", "CV Variant Used",
]

VERDICT_COLORS = {"Apply": "#2F9E44", "Maybe": "#F59F00", "Skip": "#E03131"}
VERDICT_ICONS = {"Apply": "🎯", "Maybe": "🤔", "Skip": "⏭️"}

st.markdown(
    """
    <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
    <style>
        html, body, [class*="css"] { font-family: 'Plus Jakarta Sans', sans-serif; }
        .main .block-container {padding-top: 1.5rem; padding-bottom: 3rem; max-width: 980px;}

        .hero-banner {
            background: linear-gradient(120deg, #4C6EF5 0%, #7048E8 100%);
            border-radius: 16px; padding: 28px 32px; margin-bottom: 28px;
            color: white; box-shadow: 0 8px 24px rgba(76,110,245,.25);
        }
        .hero-banner h1 { margin: 0; font-size: 1.7rem; font-weight: 800; }
        .hero-banner p { margin: 6px 0 0; opacity: .92; font-size: .95rem; }

        div[data-testid="stMetric"] {
            background-color: #f8f9fa; border: 1px solid #e9ecef;
            border-radius: 12px; padding: 1rem 1rem 0.5rem 1rem;
        }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-radius: 14px !important; box-shadow: 0 2px 10px rgba(0,0,0,.04);
        }

        .verdict-badge {
            display:inline-flex; align-items:center; gap:8px; padding: 8px 22px; border-radius: 24px;
            color: white; font-weight: 700; font-size: 1.15rem;
            box-shadow: 0 4px 14px rgba(0,0,0,.12);
        }
        .tag { display:inline-block; padding:5px 12px; margin:3px; border-radius:8px;
               font-size:0.85rem; font-weight: 500; }
        .tag-match { background:#EBFBEE; color:#2F9E44; border:1px solid #2F9E44; }
        .tag-gap { background:#FFF5F5; color:#E03131; border:1px solid #E03131; }
        .tag-flag { background:#FFF9DB; color:#E8590C; border:1px solid #F59F00; }

        .section-label {
            font-weight: 700; font-size: 1.05rem; margin: 18px 0 10px;
            display:flex; align-items:center; gap:8px;
        }
        .cv-row {
            display:flex; align-items:center; justify-content:space-between;
            background:#f8f9fa; border:1px solid #e9ecef; border-radius:10px;
            padding:10px 14px; margin-bottom:8px;
        }
        .tally-row {
            position:relative; display:flex; align-items:center; gap:12px;
            padding:12px 16px; margin-bottom:9px; border-radius:12px;
            background:#f8f9fa; border:1px solid #e9ecef; overflow:hidden;
        }
        .tally-fill {
            position:absolute; left:0; top:0; bottom:0; z-index:0; border-radius:12px;
        }
        .tally-rank { font-size:1.15rem; z-index:1; min-width:22px; text-align:center; }
        .tally-text { flex:1; font-weight:600; z-index:1; position:relative; font-size:0.92rem; }
        .tally-count {
            z-index:1; position:relative; color:white; font-weight:800;
            padding:5px 13px; border-radius:20px; font-size:.85rem; white-space:nowrap;
            box-shadow: 0 2px 8px rgba(0,0,0,.15);
        }
        .stButton>button[kind="primary"] {
            background: linear-gradient(120deg, #4C6EF5 0%, #7048E8 100%);
            border: none; font-weight: 700; box-shadow: 0 4px 14px rgba(76,110,245,.3);
            font-size: 1.1rem; padding: 12px 0;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# ============================================================
# SECRETS / CONNECTIONS
# ============================================================
def secrets_ready() -> bool:
    return "gcp_service_account" in st.secrets and "gemini" in st.secrets


@st.cache_resource(show_spinner=False)
def get_worksheet():
    """Return the JD Scans worksheet, creating it if it doesn't exist yet."""
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_name = st.secrets.get("sheet", {}).get("name", DEFAULT_SHEET_NAME)
    worksheet_name = st.secrets.get("sheet", {}).get("worksheet", DEFAULT_WORKSHEET_NAME)
    spreadsheet = client.open(sheet_name)
    try:
        ws = spreadsheet.worksheet(worksheet_name)
    except gspread.exceptions.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(title=worksheet_name, rows=1000, cols=len(SHEET_COLUMNS))
        ws.update("A1", [SHEET_COLUMNS])
    return ws


def load_history() -> pd.DataFrame:
    ws = get_worksheet()
    records = ws.get_all_records()
    if not records:
        return pd.DataFrame(columns=SHEET_COLUMNS)
    return pd.DataFrame(records)


def save_analysis(row: dict):
    ws = get_worksheet()
    ws.append_row([row.get(c, "") for c in SHEET_COLUMNS])


# ============================================================
# CV FILE EXTRACTION
# ============================================================
def extract_text_from_file(uploaded_file) -> str:
    """Pull plain text out of an uploaded PDF, DOCX, or TXT file."""
    name = uploaded_file.name.lower()
    data = uploaded_file.read()

    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(data))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    elif name.endswith(".docx"):
        doc = Document(io.BytesIO(data))
        return "\n".join(p.text for p in doc.paragraphs)
    else:  # .txt or anything else — try plain decode
        return data.decode("utf-8", errors="ignore")


# ============================================================
# GEMINI CALLS
# ============================================================
def _call_gemini_raw(prompt: str) -> str:
    api_key = st.secrets["gemini"]["api_key"]
    model = st.secrets.get("gemini", {}).get("model", "gemini-3.6-flash")
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"

    payload = {"contents": [{"parts": [{"text": prompt}]}]}
    headers = {"x-goog-api-key": api_key, "Content-Type": "application/json"}
    res = requests.post(url, json=payload, headers=headers, timeout=60)

    if not res.ok:
        raise RuntimeError(f"Gemini API returned {res.status_code}: {res.text[:300]}")

    data = res.json()
    try:
        return data["candidates"][0]["content"]["parts"][0]["text"]
    except (KeyError, IndexError):
        raise RuntimeError("Gemini response didn't contain the expected content.")


def _parse_json_response(raw_text: str) -> dict:
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text.strip(), flags=re.MULTILINE)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        raise RuntimeError("Couldn't parse Gemini's response as JSON. Raw response:\n\n" + raw_text[:500])


MATCH_PROMPT_TEMPLATE = """You are a careful, honest job-application analyst. The candidate has
{n_cvs} CV variant(s) available, listed below by filename. Compare ALL of them against the
JOB DESCRIPTION, pick the ONE that fits best, and analyze the fit using that best-matching CV.

Respond with ONLY a single valid JSON object — no markdown fences, no preamble.

JSON shape (all fields required):
{{
  "recommended_cv": "<the filename of the best-matching CV — exactly as given below>",
  "why_this_cv": "<1 sentence on why this variant beats the others, or 'only one CV provided' if just one>",
  "fit_score": <integer 1-10>,
  "verdict": "<one of: Apply, Maybe, Skip>",
  "matches": [<short strings — skills/requirements the candidate clearly has>],
  "gaps": [<short strings — skills/requirements missing or unclear>],
  "flags": [<short strings — dealbreaker-style requirements: language fluency levels,
             visa/work authorization, years-of-experience thresholds, on-site requirements.
             Empty list if none found.>],
  "reasoning": "<2-3 sentence honest explanation for the score and verdict>"
}}

Be honest and specific — do not inflate the score to be encouraging. If no CV was provided,
set recommended_cv to "none provided", still extract matches/gaps/flags from the JD alone,
set fit_score to 0 and verdict to "Maybe".

CANDIDATE'S CV VARIANTS:
{cv_block}

JOB DESCRIPTION:
{jd_text}
"""

COVER_LETTER_PROMPT_TEMPLATE = """Write a tailored, specific, non-generic cover letter for this
candidate applying to this role, using their CV and the job description below. 3-4 short
paragraphs, referencing real details from the job description — not generic filler.
Respond with ONLY the cover letter text, no preamble, no markdown formatting, no JSON.

CANDIDATE'S CV:
{cv_text}

JOB DESCRIPTION:
{jd_text}
"""


def analyze_fit(jd_text: str, cv_files: dict) -> dict:
    if cv_files:
        cv_block = "\n\n".join(f"--- {name} ---\n{text}" for name, text in cv_files.items())
    else:
        cv_block = "(no CV provided)"
    prompt = MATCH_PROMPT_TEMPLATE.format(n_cvs=len(cv_files), cv_block=cv_block, jd_text=jd_text.strip())
    return _parse_json_response(_call_gemini_raw(prompt))


def draft_cover_letter(jd_text: str, cv_text: str) -> str:
    prompt = COVER_LETTER_PROMPT_TEMPLATE.format(cv_text=cv_text.strip() or "(no CV provided)", jd_text=jd_text.strip())
    return _call_gemini_raw(prompt).strip()


# ============================================================
# BOOT CHECK
# ============================================================
if not secrets_ready():
    st.title("🧭 Second Opinion")
    st.warning(
        "**Not connected yet.** This app needs both a Google Sheets connection "
        "(reusing the same setup as your Job Application Tracker) and a Gemini API key. "
        "See the README for setup steps, then restart the app."
    )
    st.stop()

# ============================================================
# NAVIGATION
# ============================================================
st.sidebar.title("🧭 Second Opinion")
page = st.sidebar.radio("Navigate", ["📝 Analyze a JD", "📊 Insights"], label_visibility="collapsed")
st.sidebar.markdown("---")
st.sidebar.caption("Analyses are saved to your Job_Application_Tracker sheet, tab 'JD Scans'.")

if "cv_files" not in st.session_state:
    st.session_state.cv_files = {}  # filename -> extracted text
if "form_key" not in st.session_state:
    st.session_state.form_key = 0  # bumped on Clear to reset text inputs

# ============================================================
# PAGE: ANALYZE
# ============================================================
if page == "📝 Analyze a JD":
    st.markdown(
        """<div class="hero-banner"><h1>🧭 Second Opinion</h1>
        <p>Upload your CVs once, paste any job description, and get an honest read on your fit —
        score, gaps, blockers, and which CV to send.</p></div>""",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        st.markdown('<div class="section-label">📄 Your CV variants</div>', unsafe_allow_html=True)
        uploads = st.file_uploader(
            "Upload one or more CVs (PDF, DOCX, or TXT) — different filenames for different variants",
            type=["pdf", "docx", "txt"],
            accept_multiple_files=True,
            label_visibility="collapsed",
        )
        if uploads:
            for f in uploads:
                if f.name not in st.session_state.cv_files:
                    st.session_state.cv_files[f.name] = extract_text_from_file(f)

        if st.session_state.cv_files:
            for name in list(st.session_state.cv_files.keys()):
                c1, c2 = st.columns([6, 1])
                n_chars = len(st.session_state.cv_files[name])
                c1.markdown(f'<div class="cv-row">📄 <b>{name}</b> — {n_chars:,} characters</div>', unsafe_allow_html=True)
                if c2.button("✕", key=f"rm_{name}", help="Remove this CV"):
                    del st.session_state.cv_files[name]
                    st.rerun()
        else:
            st.caption("No CVs uploaded yet — the app will still extract JD requirements, but can't score your personal fit or recommend a variant.")

    # ---------- INPUT MODE ----------
    if "last_result" not in st.session_state:
        with st.container(border=True):
            st.markdown('<div class="section-label">📝 Job description</div>', unsafe_allow_html=True)
            c1, c2 = st.columns(2)
            company = c1.text_input("Company (optional)", key=f"company_{st.session_state.form_key}")
            role = c2.text_input("Role title (optional)", key=f"role_{st.session_state.form_key}")
            jd_text = st.text_area(
                "Paste the job description", height=280, placeholder="Paste the full JD here...",
                key=f"jd_{st.session_state.form_key}", label_visibility="collapsed",
            )
            analyze_clicked = st.button("🔍 Analyze", type="primary", use_container_width=True, disabled=not jd_text.strip())

        if analyze_clicked:
            with st.spinner("Comparing your CV variants against this JD..."):
                try:
                    result = analyze_fit(jd_text, st.session_state.cv_files)
                    st.session_state.last_result = result
                    st.session_state.last_jd = jd_text
                    st.session_state.last_company = company
                    st.session_state.last_role = role
                    st.rerun()
                except Exception as e:
                    st.error(f"Something went wrong: {e}")

    # ---------- RESULTS MODE ----------
    else:
        r = st.session_state.last_result
        company_suffix = f" — {st.session_state.get('last_company')}" if st.session_state.get('last_company') else ""
        st.subheader(f"Results{company_suffix}")

        nc1, nc2, nc3 = st.columns([1, 2, 1])
        with nc2:
            if st.button("🔄 New Analysis", type="primary", use_container_width=True):
                for k in ["last_result", "last_jd", "last_company", "last_role", "last_cover_letter"]:
                    st.session_state.pop(k, None)
                st.session_state.form_key += 1
                st.rerun()
        st.markdown("### ")

        with st.container(border=True):
            c1, c2 = st.columns([1, 2])
            with c1:
                st.metric("Fit Score", f"{r.get('fit_score', '—')}/10")
                verdict = r.get("verdict", "Maybe")
                color = VERDICT_COLORS.get(verdict, "#868E96")
                icon = VERDICT_ICONS.get(verdict, "")
                st.markdown(f'<span class="verdict-badge" style="background:{color}">{icon} {verdict}</span>', unsafe_allow_html=True)
            with c2:
                st.write(r.get("reasoning", ""))

            if r.get("recommended_cv") and r.get("recommended_cv") != "none provided":
                st.info(f"📌 **Recommended CV: {r['recommended_cv']}** — {r.get('why_this_cv', '')}")

            st.markdown('<div class="section-label">✅ Matches</div>', unsafe_allow_html=True)
            st.markdown("".join(f'<span class="tag tag-match">{m}</span>' for m in r.get("matches", [])) or "_None found_", unsafe_allow_html=True)

            st.markdown('<div class="section-label">❌ Gaps</div>', unsafe_allow_html=True)
            st.markdown("".join(f'<span class="tag tag-gap">{g}</span>' for g in r.get("gaps", [])) or "_None found_", unsafe_allow_html=True)

            if r.get("flags"):
                st.markdown('<div class="section-label">🚩 Flags</div>', unsafe_allow_html=True)
                st.markdown("".join(f'<span class="tag tag-flag">{f}</span>' for f in r.get("flags", [])), unsafe_allow_html=True)

        # ---- Conditional cover letter prompt ----
        verdict = r.get("verdict", "Maybe")
        with st.container(border=True):
            if verdict == "Apply":
                st.success("🎯 This looks like a strong fit — want a tailored cover letter for it?")
            elif verdict == "Maybe":
                st.warning("🤔 This one's borderline — you can still draft a cover letter if you want to apply anyway.")
            else:
                st.error("⏭️ This doesn't look like a great fit. A cover letter probably isn't worth your time here.")

            if verdict in ("Apply", "Maybe") and "last_cover_letter" not in st.session_state:
                if st.button("✉️ Draft a cover letter for this role"):
                    recommended_name = r.get("recommended_cv")
                    cv_text_for_letter = st.session_state.cv_files.get(recommended_name, "") if recommended_name else ""
                    with st.spinner("Drafting..."):
                        try:
                            st.session_state.last_cover_letter = draft_cover_letter(st.session_state.last_jd, cv_text_for_letter)
                            st.rerun()
                        except Exception as e:
                            st.error(f"Couldn't draft the cover letter: {e}")

            if "last_cover_letter" in st.session_state:
                st.markdown('<div class="section-label">✉️ Cover Letter Draft</div>', unsafe_allow_html=True)
                st.text_area("Cover letter", value=st.session_state.last_cover_letter, height=280, label_visibility="collapsed")
                st.download_button(
                    "⬇️ Download cover letter",
                    data=st.session_state.last_cover_letter,
                    file_name=f"cover_letter_{(st.session_state.get('last_company') or 'draft').replace(' ', '_')}.txt",
                )

        if st.button("💾 Save this analysis to your tracker", use_container_width=True):
            save_analysis({
                "Date": datetime.now().strftime("%Y-%m-%d"),
                "Company": st.session_state.get("last_company", ""),
                "Role": st.session_state.get("last_role", ""),
                "Fit Score": r.get("fit_score", ""),
                "Verdict": r.get("verdict", ""),
                "Matches": "; ".join(r.get("matches", [])),
                "Gaps": "; ".join(r.get("gaps", [])),
                "Flags": "; ".join(r.get("flags", [])),
                "CV Variant Used": r.get("recommended_cv", ""),
            })
            st.success("Saved ✅")


# ============================================================
# PAGE: INSIGHTS
# ============================================================
elif page == "📊 Insights":
    st.markdown(
        """<div class="hero-banner"><h1>📊 Insights</h1>
        <p>Built automatically from every JD you've analyzed and saved — no extra work needed.</p></div>""",
        unsafe_allow_html=True,
    )

    df = load_history()

    if df.empty:
        st.info("No saved analyses yet — analyze and save a few JDs to see patterns here.")
    else:
        df["Fit Score"] = pd.to_numeric(df["Fit Score"], errors="coerce")

        c1, c2, c3 = st.columns(3)
        c1.metric("JDs analyzed", len(df))
        c2.metric("Average fit score", f"{df['Fit Score'].mean():.1f}/10")
        apply_rate = (df["Verdict"] == "Apply").sum() / len(df) * 100
        c3.metric("Apply rate", f"{apply_rate:.0f}%")

        MEDALS = {0: "🥇", 1: "🥈", 2: "🥉"}

        def tally_list_html(series: pd.Series, color: str, fill_rgba: str) -> str:
            max_count = int(series.max())
            rows = []
            for i, (text, count) in enumerate(series.items()):
                pct = int(count / max_count * 100)
                rank = MEDALS.get(i, f"#{i + 1}")
                safe_text = html.escape(str(text))
                rows.append(
                    f'<div class="tally-row">'
                    f'<div class="tally-fill" style="width:{pct}%; background:{fill_rgba};"></div>'
                    f'<div class="tally-rank">{rank}</div>'
                    f'<div class="tally-text">{safe_text}</div>'
                    f'<div class="tally-count" style="background:{color};">×{count}</div>'
                    f'</div>'
                )
            return "".join(rows)

        col1, col2 = st.columns(2)

        with col1:
            with st.container(border=True):
                st.markdown('<div class="section-label">🔻 Most common gaps</div>', unsafe_allow_html=True)
                all_gaps = df["Gaps"].dropna().str.split("; ").explode()
                all_gaps = all_gaps[all_gaps.str.strip() != ""]
                top_gaps = all_gaps.value_counts().head(8)
                if not top_gaps.empty:
                    st.markdown(tally_list_html(top_gaps, "#E03131", "rgba(224,49,49,.16)"), unsafe_allow_html=True)
                else:
                    st.caption("No gaps recorded yet.")

        with col2:
            with st.container(border=True):
                st.markdown('<div class="section-label">🚩 Most common flags</div>', unsafe_allow_html=True)
                all_flags = df["Flags"].dropna().str.split("; ").explode()
                all_flags = all_flags[all_flags.str.strip() != ""]
                top_flags = all_flags.value_counts().head(8)
                if not top_flags.empty:
                    st.markdown(tally_list_html(top_flags, "#F59F00", "rgba(245,159,0,.18)"), unsafe_allow_html=True)
                else:
                    st.caption("No flags recorded yet.")

        with st.container(border=True):
            st.markdown('<div class="section-label">📈 Fit score over time</div>', unsafe_allow_html=True)
            trend = df.dropna(subset=["Fit Score", "Date"]).copy()
            trend["Date"] = pd.to_datetime(trend["Date"], errors="coerce")
            trend = trend.dropna(subset=["Date"]).sort_values("Date")
            if len(trend) >= 2:
                fig3 = go.Figure(
                    go.Scatter(
                        x=trend["Date"], y=trend["Fit Score"], mode="lines+markers",
                        line=dict(color="#4C6EF5", width=3), marker=dict(size=9),
                    )
                )
                fig3.update_layout(height=300, margin=dict(t=10, b=10, l=10, r=10), plot_bgcolor="white", yaxis_range=[0, 10])
                st.plotly_chart(fig3, use_container_width=True)
            else:
                st.caption("Analyze and save a few more JDs to see how your fit score trends over time.")

        with st.container(border=True):
            st.markdown('<div class="section-label">🗂️ All analyses</div>', unsafe_allow_html=True)
            st.dataframe(df, use_container_width=True, hide_index=True)

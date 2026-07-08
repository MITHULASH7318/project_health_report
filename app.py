"""
Project Health Reporting Agent -- Streamlit App
=================================================
Behaves like a company knowledge chatbot, not a file-upload utility:
the project plans in `sample_data/` (swap in your live PMO exports) are
ingested automatically on startup -- no manual upload needed for the data
leadership already owns. A chat interface with preset quick-questions sits
on top, plus a free-text box for anything else. Uploading additional
files is still available, but demoted to an optional "add a project" step.

Run locally:
    streamlit run app.py

Deploy: see README_STREAMLIT.md
"""

import glob
import json
import os
import tempfile

import pandas as pd
import streamlit as st

from agent import analyze, enrich_with_llm, WEIGHTS, RAG_EMOJI

# =============================================================================
# PASTE YOUR OPENROUTER API KEY HERE (between the quotes)
# Get one at https://openrouter.ai/keys
# WARNING: if you ever push this file to a public GitHub repo, remove the key
# first (or it becomes visible to anyone who can see the repo).
# =============================================================================
OPENROUTER_API_KEY = ""
st.set_page_config(page_title="Project Health Agent", page_icon="\U0001F4CA", layout="wide")

RAG_COLOR = {"Red": "#C0392B", "Amber": "#D98E04", "Green": "#1E8449"}
DEFAULT_DATA_DIR = "sample_data"


# ---------------------------------------------------------------------------
# Data loading (auto-ingest, like a RAG bot ingesting its default corpus)
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def load_default_portfolio(data_dir):
    files = sorted(glob.glob(os.path.join(data_dir, "*.xlsx")))
    results, errors = [], []
    for fp in files:
        try:
            results.append(analyze(fp))
        except Exception as e:
            errors.append((os.path.basename(fp), str(e)))
    return results, errors


def analyze_uploaded(file):
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(file.getbuffer())
        tmp_path = tmp.name
    try:
        return analyze(tmp_path)
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Chat answering -- LLM-backed if a key is present, rule-based fallback
# ---------------------------------------------------------------------------

def portfolio_context(results):
    """Compact JSON context handed to the LLM, or scanned by the fallback."""
    return [
        {
            "project_name": r.project_name,
            "project_manager": r.project_manager,
            "rag": r.rag,
            "composite_score": r.composite_score,
            "scores": r.scores,
            "reasons": r.reasons,
            "metrics": r.metrics,
            "narrative": r.narrative,
        }
        for r in results
    ]


def answer_with_openrouter(question, results, api_key=None, model="openai/gpt-4o-mini"):
    api_key = api_key or os.environ.get("OPENROUTER_API_KEY")
    if not api_key:
        return None
    try:
        import requests
    except ImportError:
        return None
    try:
        context = json.dumps(portfolio_context(results), default=str)
        prompt = f"""You are a PMO analyst chatbot embedded in a project health
dashboard. Answer the question using ONLY the structured project data
below. Be concise (3-6 sentences unless asked for detail). Do not invent
facts not present in the data.

PROJECT DATA:
{context}

QUESTION: {question}
"""
        resp = requests.post(
            url="https://openrouter.ai/api/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            json={
                "model": model,
                "messages": [{"role": "user", "content": prompt}],
                "max_tokens": 500,
            },
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        return data["choices"][0]["message"]["content"].strip()
    except Exception:
        return None


def answer_with_llm(question, results):
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return None
    try:
        import anthropic
    except ImportError:
        return None
    try:
        client = anthropic.Anthropic(api_key=api_key)
        context = json.dumps(portfolio_context(results), default=str)
        prompt = f"""You are a PMO analyst chatbot embedded in a project health
dashboard. Answer the question using ONLY the structured project data
below. Be concise (3-6 sentences unless asked for detail). Do not invent
facts not present in the data.

PROJECT DATA:
{context}

QUESTION: {question}
"""
        resp = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=500,
            messages=[{"role": "user", "content": prompt}],
        )
        return "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
    except Exception:
        return None


def answer_rule_based(question, results):
    """Deterministic fallback so the chatbot never goes blank without an API key."""
    q = question.lower()

    if not results:
        return "No project data is loaded yet."

    if any(k in q for k in ["most at risk", "worst", "biggest risk", "which project is red"]):
        worst = min(results, key=lambda r: r.composite_score)
        return (f"**{worst.project_name}** is the highest-risk project right now, rated "
                f"**{worst.rag}** ({worst.composite_score:.0f}/100). Key driver: {worst.reasons[0]}")

    if any(k in q for k in ["block", "stuck", "blocker"]):
        lines = []
        for r in results:
            m = r.metrics
            lines.append(f"- **{r.project_name}**: {m['overdue_incomplete_count']} overdue task(s) "
                          f"({m['critical_overdue_count']} critical-path), {m['at_risk_flagged']} flagged at-risk, "
                          f"{m['on_hold_flagged']} on hold.")
        return "Current blockers by project:\n" + "\n".join(lines)

    if any(k in q for k in ["compare", "trend", "pattern", "both", "across project"]):
        lines = []
        for r in results:
            pct = f"{r.metrics['pct_complete']*100:.0f}% complete" if r.metrics['pct_complete'] is not None else ""
            lines.append(f"- **{r.project_name}**: {r.rag} ({r.composite_score:.0f}/100){', ' + pct if pct else ''}")
        return "Portfolio comparison:\n" + "\n".join(lines)

    if any(k in q for k in ["summary", "overview", "executive", "status"]):
        lines = [f"**{r.project_name}** ({r.rag}, {r.composite_score:.0f}/100): {r.narrative}" for r in results]
        return "\n\n".join(lines)

    # default: try to match a project name mentioned in the question
    for r in results:
        short = r.project_name.split(" - ")[-1].split(" ")[0].lower()
        if short in q or r.project_name.lower() in q:
            return f"**{r.project_name}** ({r.rag}, {r.composite_score:.0f}/100): {r.narrative}"

    return ("I can answer questions like *\"which project is most at risk?\"*, "
            "*\"what's blocking each project?\"*, *\"compare both projects\"*, or "
            "*\"give me the executive summary\"*. Try one of the quick-question buttons above, "
            "or set ANTHROPIC_API_KEY for open-ended Q&A.")


def answer(question, results, openrouter_key=None):
    llm_answer = answer_with_openrouter(question, results, api_key=openrouter_key)
    if not llm_answer:
        llm_answer = answer_with_llm(question, results)
    return llm_answer if llm_answer else answer_rule_based(question, results)


# ---------------------------------------------------------------------------
# UI helpers
# ---------------------------------------------------------------------------

def render_project_detail(ph):
    st.subheader(ph.project_name)
    st.caption(f"Project Manager: {ph.project_manager}  |  Report date: {ph.report_date}")
    color = RAG_COLOR.get(ph.rag, "#888")
    st.markdown(
        f'<div style="display:flex;align-items:center;gap:14px;margin:6px 0 18px 0;">'
        f'<div style="background:{color};color:white;font-weight:700;font-size:22px;'
        f'padding:10px 22px;border-radius:10px;">{ph.rag.upper()}</div>'
        f'<div style="font-size:22px;font-weight:700;color:{color};">{ph.composite_score:.0f}/100</div></div>',
        unsafe_allow_html=True,
    )
    st.markdown("**Executive Summary**")
    st.write(ph.narrative)

    cols = st.columns(5)
    for col, (dim, weight) in zip(cols, WEIGHTS.items()):
        with col:
            st.metric(dim.replace("_", " ").title(), f"{ph.scores[dim]:.0f}/100", f"weight {int(weight*100)}%")

    with st.expander("Key drivers"):
        for r in ph.reasons:
            st.markdown(f"- {r}")

    with st.expander("Underlying metrics"):
        m = ph.metrics
        st.write(f"**Tasks:** {m['total_tasks']} total \u2014 {m['status_counts']}")
        if m["pct_complete"] is not None:
            line = f"**% Complete:** {m['pct_complete']*100:.0f}%"
            if m["pct_time_elapsed"] is not None:
                line += f" vs. {m['pct_time_elapsed']*100:.0f}% of timeline elapsed"
            st.write(line)
        st.write(f"**Task-level schedule health flags:** {m['health_counts']}")
        st.write(f"**Overdue & incomplete tasks:** {m['overdue_incomplete_count']} (critical-path: {m['critical_overdue_count']})")
        st.write(f"**At-risk flagged:** {m['at_risk_flagged']}, **On hold:** {m['on_hold_flagged']}")
        st.write(f"**Average active-task schedule variance:** {m['avg_variance_days']} days")
        st.write(f"**Stakeholder sentiment ratio:** {m['sentiment_ratio']}")
        if m.get("source_schedule_health"):
            st.write(f"**Source tool's own Schedule Health tag:** {m['source_schedule_health']}")

    if ph.data_quality_notes:
        with st.expander("Data quality notes"):
            for n in ph.data_quality_notes:
                st.markdown(f"- {n}")

    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button("Download JSON", data=json.dumps(ph.__dict__, indent=2, default=str),
                            file_name=f"{ph.project_name}_health_{ph.report_date}.json",
                            mime="application/json", key=f"json_{ph.project_name}")
    with dl2:
        st.download_button("Download Markdown report", data=build_markdown(ph),
                            file_name=f"{ph.project_name}_health_{ph.report_date}.md",
                            mime="text/markdown", key=f"md_{ph.project_name}")


def build_markdown(ph):
    m = ph.metrics
    lines = [
        "# Weekly Project Health Report\n",
        f"**Project:** {ph.project_name}  ",
        f"**Project Manager:** {ph.project_manager}  ",
        f"**Report Date:** {ph.report_date}  ",
        f"**Status:** {RAG_EMOJI.get(ph.rag,'')} **{ph.rag}**  (composite score {ph.composite_score}/100)\n",
        "## Executive Summary\n", ph.narrative + "\n",
        "## Score Breakdown\n", "| Dimension | Weight | Score /100 |", "|---|---|---|",
    ]
    for k, w in WEIGHTS.items():
        lines.append(f"| {k.replace('_',' ').title()} | {int(w*100)}% | {ph.scores[k]} |")
    lines.append("\n## Key Drivers\n")
    lines += [f"- {r}" for r in ph.reasons]
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Session state
# ---------------------------------------------------------------------------

if "chat_history" not in st.session_state:
    st.session_state.chat_history = []
if "extra_results" not in st.session_state:
    st.session_state.extra_results = []

default_results, default_errors = load_default_portfolio(DEFAULT_DATA_DIR)
all_results = default_results + st.session_state.extra_results

# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------

st.sidebar.title("\U0001F4CA Project Health Agent")
st.sidebar.write(
    f"Auto-loaded **{len(default_results)} project(s)** from `{DEFAULT_DATA_DIR}/` on startup -- "
    "no manual upload needed. Swap in your live PMO exports there to make this the default view "
    "for your whole team."
)
for name, err in default_errors:
    st.sidebar.error(f"Failed to load {name}: {err}")

has_anthropic = bool(os.environ.get("ANTHROPIC_API_KEY"))
active_openrouter_key = OPENROUTER_API_KEY or os.environ.get("OPENROUTER_API_KEY")

if active_openrouter_key:
    st.sidebar.success("Open-ended Q&A is active.")
elif has_anthropic:
    st.sidebar.success("Open-ended Q&A is active.")
else:
    st.sidebar.info(
        "The chat answers the 4 preset questions using built-in logic. "
        "To enable open-ended Q&A, paste an OpenRouter key into OPENROUTER_API_KEY at the top of app.py."
    )

with st.sidebar.expander("+ Add another project plan"):
    uploaded = st.file_uploader("Upload .xlsx", type=["xlsx"], accept_multiple_files=True, key="uploader")
    if uploaded:
        for f in uploaded:
            if f.name not in [r.source_file for r in st.session_state.extra_results]:
                try:
                    st.session_state.extra_results.append(analyze_uploaded(f))
                except Exception as e:
                    st.sidebar.error(f"Failed to analyze {f.name}: {e}")
        st.rerun()

st.sidebar.markdown("---")
st.sidebar.caption("Same scoring engine as agent.py (CLI) -- results always match.")

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

st.title("Project Health Reporting Agent")

if not all_results:
    st.warning(f"No project data found in `{DEFAULT_DATA_DIR}/`. Add `.xlsx` files there, or use "
               "'Add another project plan' in the sidebar.")
    st.stop()

# --- Portfolio overview ---
st.header("Portfolio Overview")
df = pd.DataFrame([
    {
        "Project": r.project_name, "PM": r.project_manager, "RAG": r.rag, "Score": r.composite_score,
        "% Complete": f"{r.metrics['pct_complete']*100:.0f}%" if r.metrics["pct_complete"] is not None else "n/a",
        "Overdue tasks": r.metrics["overdue_incomplete_count"],
        "Critical overdue": r.metrics["critical_overdue_count"],
    }
    for r in all_results
])


def highlight_rag(val):
    color = RAG_COLOR.get(val, "")
    return f"background-color:{color};color:white;font-weight:600;" if color else ""


st.dataframe(df.style.applymap(highlight_rag, subset=["RAG"]), use_container_width=True, hide_index=True)

counts = df["RAG"].value_counts()
c1, c2, c3 = st.columns(3)
c1.metric("\U0001F534 Red", int(counts.get("Red", 0)))
c2.metric("\U0001F7E0 Amber", int(counts.get("Amber", 0)))
c3.metric("\U0001F7E2 Green", int(counts.get("Green", 0)))

st.download_button("Download portfolio roll-up (JSON)",
                    data=json.dumps([r.__dict__ for r in all_results], indent=2, default=str),
                    file_name="portfolio_rollup.json", mime="application/json")

st.markdown("---")

# --- Chat interface ---
st.header("Ask about your portfolio")
st.caption("Quick questions, or type your own below.")

qcols = st.columns(4)
presets = [
    "Which project is most at risk?",
    "What's blocking each project?",
    "Compare both projects",
    "Give me the executive summary",
]
clicked = None
for col, preset in zip(qcols, presets):
    if col.button(preset, use_container_width=True):
        clicked = preset

for role, msg in st.session_state.chat_history:
    with st.chat_message(role):
        st.markdown(msg)

typed = st.chat_input("Ask a question about these projects...")
question = clicked or typed

if question:
    st.session_state.chat_history.append(("user", question))
    with st.chat_message("user"):
        st.markdown(question)
    with st.chat_message("assistant"):
        with st.spinner("Thinking..."):
            resp = answer(question, all_results, openrouter_key=active_openrouter_key)
        st.markdown(resp)
    st.session_state.chat_history.append(("assistant", resp))

st.markdown("---")

# --- Per-project detail ---
st.header("Project Detail")
tabs = st.tabs([f"{RAG_EMOJI.get(r.rag,'')} {r.project_name}" for r in all_results])
for tab, ph in zip(tabs, all_results):
    with tab:
        render_project_detail(ph)

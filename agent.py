#!/usr/bin/env python3
"""
Project Health Reporting Agent
================================
Reads a Smartsheet-style project plan export (.xlsx), computes a RAG
(Red / Amber / Green) status using a documented, deterministic scoring
framework (see RAG_Methodology.docx), and produces:

  1. A machine-readable JSON health record (for dashboards / history)
  2. A plain-English Markdown report a PM or VP can read directly

The agent is intentionally rule-based at its core (so results are
reproducible and auditable) but will optionally call the Claude API
(if ANTHROPIC_API_KEY is set) to turn the computed signals into a
sharper, more natural executive narrative. Without an API key, it
falls back to a solid template-based narrative -- the agent never
fails or blocks on the absence of an LLM.

Usage
-----
    python agent.py sample_data/Project_Plan_B.xlsx
    python agent.py sample_data/*.xlsx --outdir outputs
    python agent.py sample_data/*.xlsx --json-only     # for CI / cron

Handles messy data gracefully: missing columns, #UNPARSEABLE cells,
blank dates, mixed variance formats ("-2d", "0", None), etc. Any
row/field that can't be parsed is skipped and logged, never crashes
the run.
"""

import argparse
import json
import os
import re
import sys
import glob
import datetime as dt
from dataclasses import dataclass, asdict

import openpyxl

TODAY = dt.datetime.now()

# ---------------------------------------------------------------------------
# Data loading helpers
# ---------------------------------------------------------------------------

NEGATIVE_KEYWORDS = [
    "delay", "delayed", "impact", "impacted", "pending", "blocked", "block",
    "risk", "issue", "concern", "escalat", "slip", "slipped", "behind",
    "waiting", "hold", "gap", "missing", "reschedul", "postpone", "overdue",
    "not provided", "not received", "unable", "fail", "problem",
]
POSITIVE_KEYWORDS = [
    "complete", "completed", "covered", "on track", "on-track", "approved",
    "signed off", "sign off", "sign-off", "confirmed", "resolved", "closed",
    "no issues", "good progress", "ahead", "done",
]


def _clean(v):
    """Normalize a cell value; treat Smartsheet error strings as missing."""
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        if s == "" or s.upper() == "#UNPARSEABLE":
            return None
        return s
    return v


def parse_variance_days(v):
    """Variance column comes as '-2d', '0', '6d', or a raw number. Returns int days (negative = behind) or None."""
    v = _clean(v)
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return int(round(v))
    m = re.match(r"^(-?\d+)\s*d?$", str(v).strip())
    if m:
        return int(m.group(1))
    return None


def to_pct(v):
    """% Complete may be a 0-1 float, a 0-100 number, or messy text."""
    v = _clean(v)
    if v is None:
        return None
    try:
        f = float(v)
    except (TypeError, ValueError):
        return None
    if f > 1.0:
        f = f / 100.0
    return max(0.0, min(1.0, f))


def to_date(v):
    v = _clean(v)
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    try:
        return dt.datetime.fromisoformat(str(v))
    except ValueError:
        return None


def load_sheet_as_dicts(ws):
    headers = [_clean(c.value) for c in ws[1]]
    rows = []
    for r in range(2, ws.max_row + 1):
        row = {}
        empty = True
        for ci, h in enumerate(headers, start=1):
            if not h:
                continue
            val = ws.cell(r, ci).value
            row[h] = val
            if _clean(val) is not None:
                empty = False
        if not empty:
            rows.append(row)
    return rows


def find_main_task_sheet(wb):
    for name in wb.sheetnames:
        if name.strip().lower() not in ("comments", "summary"):
            return name
    return wb.sheetnames[0]


def sentiment_scan(texts):
    """Very lightweight keyword-based sentiment used as a stakeholder-sentiment
    signal. Not meant to be a general-purpose NLP sentiment model -- just a
    transparent, auditable proxy since we have no survey/CSAT data source."""
    neg, pos = 0, 0
    hits = []
    for t in texts:
        if not t:
            continue
        low = str(t).lower()
        for kw in NEGATIVE_KEYWORDS:
            if kw in low:
                neg += 1
                hits.append((t, "negative", kw))
                break
        else:
            for kw in POSITIVE_KEYWORDS:
                if kw in low:
                    pos += 1
                    hits.append((t, "positive", kw))
                    break
    total = neg + pos
    if total == 0:
        return 0.5, hits  # neutral / no signal
    return pos / total, hits


# ---------------------------------------------------------------------------
# Core data model
# ---------------------------------------------------------------------------

@dataclass
class ProjectHealth:
    project_name: str
    project_manager: str
    source_file: str
    report_date: str
    rag: str
    composite_score: float
    scores: dict
    metrics: dict
    reasons: list
    data_quality_notes: list
    narrative: str = ""


# ---------------------------------------------------------------------------
# Metric extraction
# ---------------------------------------------------------------------------

def extract_summary(wb):
    if "Summary" not in wb.sheetnames:
        return {}
    ws = wb["Summary"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = _clean(ws.cell(r, 1).value)
        v = _clean(ws.cell(r, 2).value)
        if k:
            out[k] = v
    return out


def extract_comments(wb):
    if "Comments" not in wb.sheetnames:
        return []
    ws = wb["Comments"]
    out = []
    for r in range(1, ws.max_row + 1):
        row_ref = _clean(ws.cell(r, 1).value)
        text = _clean(ws.cell(r, 2).value)
        author = _clean(ws.cell(r, 3).value)
        date = _clean(ws.cell(r, 4).value)
        if text:
            out.append({"row_ref": row_ref, "text": text, "author": author, "date": date})
    return out


def analyze(file_path):
    notes = []
    wb = openpyxl.load_workbook(file_path, data_only=True)
    summary = extract_summary(wb)
    comments = extract_comments(wb)

    main_sheet_name = find_main_task_sheet(wb)
    ws = wb[main_sheet_name]
    tasks = load_sheet_as_dicts(ws)
    if not tasks:
        notes.append("Main task sheet had no readable rows.")

    project_name = summary.get("Project Name") or None
    project_manager = summary.get("Project Manager") or None

    # project name/PM fallback to first task row if Summary sheet is blank
    if not project_name:
        for t in tasks:
            if _clean(t.get("Task Name")):
                project_name = t.get("Task Name")
                break
        notes.append("Project Name missing from Summary sheet; used first task row name as fallback.")
    if not project_manager:
        for t in tasks:
            pm = _clean(t.get("Project Manager"))
            if pm:
                project_manager = pm
                break
        if not project_manager:
            project_manager = "Unassigned"
            notes.append("Project Manager not found anywhere in the file.")

    total_tasks = len(tasks)
    status_counts = {}
    for t in tasks:
        s = _clean(t.get("Status")) or "Unknown"
        status_counts[s] = status_counts.get(s, 0) + 1

    completed = status_counts.get("Completed", 0)
    not_applicable = status_counts.get("Not Applicable", 0)
    countable = total_tasks - not_applicable if total_tasks else 0

    # --- % complete: prefer Summary (already computed by source system) ---
    pct_complete = to_pct(summary.get("% Complete"))
    if pct_complete is None and countable:
        pct_complete = completed / countable
        notes.append("% Complete not found in Summary sheet; derived from task status counts.")

    # --- project start/end for schedule-elapsed proxy ---
    proj_start = to_date(summary.get("Project Start Date"))
    proj_end = to_date(summary.get("Project End Date"))
    if not proj_start or not proj_end:
        starts = [to_date(t.get("Start Date")) for t in tasks]
        ends = [to_date(t.get("End Date")) for t in tasks]
        starts = [d for d in starts if d]
        ends = [d for d in ends if d]
        if starts and ends:
            proj_start = proj_start or min(starts)
            proj_end = proj_end or max(ends)
        notes.append("Project start/end date missing from Summary; derived from min/max task dates.")

    pct_elapsed = None
    if proj_start and proj_end and proj_end > proj_start:
        pct_elapsed = (TODAY - proj_start).days / (proj_end - proj_start).days
        pct_elapsed = max(0.0, min(1.2, pct_elapsed))  # allow slight overrun signal

    schedule_gap = None
    if pct_complete is not None and pct_elapsed is not None:
        schedule_gap = pct_complete - pct_elapsed

    # --- task-level Schedule Health flags (rolled up by source PM tool) ---
    health_counts = {"Red": 0, "Yellow": 0, "Green": 0, "Other": 0}
    for t in tasks:
        h = _clean(t.get("Schedule Health"))
        if h in health_counts:
            health_counts[h] += 1
        elif h:
            health_counts["Other"] += 1
    flagged_total = sum(health_counts.values()) or 1
    pct_red = health_counts["Red"] / flagged_total
    pct_yellow = health_counts["Yellow"] / flagged_total

    # --- blockers / risk flags ---
    at_risk_flagged = sum(1 for t in tasks if str(_clean(t.get("At Risk?"))).lower() in ("true", "yes", "high"))
    on_hold_flagged = sum(1 for t in tasks if str(_clean(t.get("On Hold?"))).lower() in ("true", "yes"))
    critical_tasks = [t for t in tasks if str(_clean(t.get("Critical ?"))).lower() == "true"]

    overdue_incomplete = []
    for t in tasks:
        end = to_date(t.get("End Date"))
        status = _clean(t.get("Status"))
        if end and end < TODAY and status not in ("Completed", "Not Applicable", None):
            overdue_incomplete.append(t)
    critical_overdue = [t for t in overdue_incomplete if t in critical_tasks]

    # Variance reflects baseline-vs-actual drift. For tasks already Completed,
    # that drift is historical and already absorbed -- it shouldn't count as a
    # live blocker. We use only *incomplete* tasks' variance to drive the
    # "currently slipping" signals used in scoring.
    active_variances = [
        parse_variance_days(t.get("Variance")) for t in tasks
        if _clean(t.get("Status")) in ("In Progress", "On Hold")
    ]
    active_variances = [v for v in active_variances if v is not None]
    slipping_tasks = [v for v in active_variances if v <= -5]
    avg_variance = sum(active_variances) / len(active_variances) if active_variances else 0

    # --- stakeholder sentiment ---
    comment_texts = [c["text"] for c in comments]
    comment_texts += [_clean(t.get("Status Comment")) for t in tasks if _clean(t.get("Status Comment"))]
    sentiment_ratio, sentiment_hits = sentiment_scan(comment_texts)
    if not comment_texts:
        notes.append("No free-text comments found; stakeholder sentiment defaulted to neutral (0.5).")

    metrics = dict(
        total_tasks=total_tasks,
        status_counts=status_counts,
        pct_complete=pct_complete,
        pct_time_elapsed=pct_elapsed,
        schedule_gap=schedule_gap,
        health_counts=health_counts,
        pct_red_tasks=pct_red,
        pct_yellow_tasks=pct_yellow,
        at_risk_flagged=at_risk_flagged,
        on_hold_flagged=on_hold_flagged,
        critical_task_count=len(critical_tasks),
        overdue_incomplete_count=len(overdue_incomplete),
        critical_overdue_count=len(critical_overdue),
        avg_variance_days=round(avg_variance, 1),
        slipping_tasks_count=len(slipping_tasks),
        comment_count=len(comment_texts),
        sentiment_ratio=round(sentiment_ratio, 2),
        sentiment_hits=sentiment_hits[:8],
        project_start=proj_start.strftime("%Y-%m-%d") if proj_start else None,
        project_end=proj_end.strftime("%Y-%m-%d") if proj_end else None,
        source_schedule_health=summary.get("Schedule Health"),
        source_project_stage=summary.get("Project Stage"),
        source_at_risk=summary.get("At Risk"),
    )

    scores = score_dimensions(metrics)
    composite, rag, reasons = compute_rag(scores, metrics)

    narrative = build_narrative(project_name, project_manager, rag, composite, scores, metrics, reasons)

    return ProjectHealth(
        project_name=project_name or os.path.basename(file_path),
        project_manager=project_manager,
        source_file=os.path.basename(file_path),
        report_date=TODAY.strftime("%Y-%m-%d"),
        rag=rag,
        composite_score=round(composite, 1),
        scores=scores,
        metrics=metrics,
        reasons=reasons,
        data_quality_notes=notes,
        narrative=narrative,
    )


# ---------------------------------------------------------------------------
# Scoring / RAG logic  (mirrors RAG_Methodology.docx -- keep in sync)
# ---------------------------------------------------------------------------

WEIGHTS = {
    "schedule_adherence": 0.35,
    "milestone_health": 0.20,
    "blockers_risk": 0.20,
    "stakeholder_sentiment": 0.15,
    "burn_proxy": 0.10,
}


def _clip(x, lo=0, hi=100):
    return max(lo, min(hi, x))


def score_dimensions(m):
    scores = {}

    # 1. Schedule adherence: actual % complete vs. % time elapsed.
    if m["schedule_gap"] is not None:
        # 0 gap -> 100; every 10 points of gap costs 40 score points
        scores["schedule_adherence"] = _clip(100 + m["schedule_gap"] * 400)
    else:
        scores["schedule_adherence"] = 60  # unknown -> mild caution, not a crash
    # penalize for a meaningfully negative average task variance too
    if m["avg_variance_days"] < 0:
        scores["schedule_adherence"] = _clip(scores["schedule_adherence"] + m["avg_variance_days"] * 1.5)

    # 2. Milestone / phase health: proportion of tasks flagged Red/Yellow by
    #    the source schedule-health rollup, plus overdue-incomplete work
    #    (normalized to project size so a 500-task and a 30-task plan are
    #    compared fairly).
    total = max(1, m["total_tasks"])
    health_penalty = m["pct_red_tasks"] * 100 + m["pct_yellow_tasks"] * 40
    overdue_ratio = m["overdue_incomplete_count"] / total
    overdue_penalty = min(40, overdue_ratio * 200)
    scores["milestone_health"] = _clip(100 - health_penalty - overdue_penalty)

    # 3. Blockers & risk flags -- normalized to project/active-task size so
    #    counts are comparable across differently-sized plans. Critical-path
    #    overdue work is the one exception left as an absolute count: even
    #    one blocked critical task matters regardless of project size.
    at_risk_ratio = m["at_risk_flagged"] / total
    on_hold_ratio = m["on_hold_flagged"] / total
    active_count = max(1, m["status_counts"].get("In Progress", 0) + m["status_counts"].get("On Hold", 0))
    slipping_ratio = m["slipping_tasks_count"] / active_count
    blocker_penalty = (
        min(30, at_risk_ratio * 300)
        + min(20, on_hold_ratio * 300)
        + min(40, m["critical_overdue_count"] * 10)
        + min(30, slipping_ratio * 60)
    )
    scores["blockers_risk"] = _clip(100 - blocker_penalty)

    # 4. Stakeholder sentiment (keyword-based ratio 0-1 -> 0-100)
    scores["stakeholder_sentiment"] = _clip(m["sentiment_ratio"] * 100)

    # 5. Budget burn proxy (no cost data in source -- schedule-based proxy)
    if m["pct_complete"] is not None and m["pct_time_elapsed"] is not None and m["pct_time_elapsed"] > 0:
        burn_ratio = m["pct_complete"] / m["pct_time_elapsed"]
        # burn_ratio ~1.0 is healthy; <0.7 means falling behind effort pace
        scores["burn_proxy"] = _clip(50 + (burn_ratio - 1) * 150)
    else:
        scores["burn_proxy"] = 60

    return {k: round(v, 1) for k, v in scores.items()}


def compute_rag(scores, m):
    composite = sum(scores[k] * WEIGHTS[k] for k in WEIGHTS)
    reasons = []

    rag = "Green"
    if composite < 60:
        rag = "Red"
    elif composite < 80:
        rag = "Amber"

    # --- hard override rules: some conditions demand attention regardless of composite ---
    if m["critical_overdue_count"] >= 1:
        if rag == "Green":
            rag = "Amber"
        reasons.append(f"{m['critical_overdue_count']} critical-path task(s) are overdue and incomplete.")
    if m["pct_red_tasks"] >= 0.15:
        rag = "Red"
        reasons.append(f"{m['pct_red_tasks']*100:.0f}% of tasks are flagged Red for schedule health.")
    if m["schedule_gap"] is not None and m["schedule_gap"] <= -0.20:
        rag = "Red"
        reasons.append(f"Project is {abs(m['schedule_gap'])*100:.0f} points behind its expected time-based completion pace.")

    # component-level explanations (always include top 2 weakest dimensions)
    weakest = sorted(scores.items(), key=lambda kv: kv[1])[:2]
    for dim, val in weakest:
        if val < 80:
            reasons.append(f"{dim.replace('_',' ').title()} scored {val}/100 (weight {int(WEIGHTS[dim]*100)}%).")

    if not reasons:
        reasons.append("All tracked signals are within healthy thresholds.")

    return composite, rag, reasons


# ---------------------------------------------------------------------------
# Narrative generation (rule-based; optionally sharpened by Claude API)
# ---------------------------------------------------------------------------

def build_narrative(name, pm, rag, composite, scores, m, reasons):
    lines = []
    lines.append(f"**{name}** is currently rated **{rag}** (composite health score {composite:.0f}/100).")

    pc = m["pct_complete"]
    pe = m["pct_time_elapsed"]
    if pc is not None and pe is not None:
        pc_pct, pe_pct = pc * 100, pe * 100
        if pc_pct + 5 < pe_pct:
            lines.append(
                f"The project has completed {pc_pct:.0f}% of scope against roughly {pe_pct:.0f}% of the "
                f"planned timeline elapsed -- it is running behind pace."
            )
        elif pc_pct > pe_pct + 5:
            lines.append(
                f"The project has completed {pc_pct:.0f}% of scope against roughly {pe_pct:.0f}% of the "
                f"planned timeline elapsed -- it is running ahead of pace."
            )
        else:
            lines.append(
                f"The project has completed {pc_pct:.0f}% of scope, tracking closely with the "
                f"{pe_pct:.0f}% of the timeline that has elapsed."
            )

    if m["overdue_incomplete_count"]:
        lines.append(
            f"{m['overdue_incomplete_count']} task(s) are past their planned end date and not yet complete"
            + (f", including {m['critical_overdue_count']} on the critical path." if m["critical_overdue_count"] else ".")
        )

    if m["at_risk_flagged"] or m["on_hold_flagged"]:
        lines.append(
            f"{m['at_risk_flagged']} task(s) are explicitly flagged at risk and "
            f"{m['on_hold_flagged']} are on hold."
        )

    if m["comment_count"]:
        tone = "mixed" if 0.35 < m["sentiment_ratio"] < 0.65 else ("positive" if m["sentiment_ratio"] >= 0.65 else "negative")
        lines.append(f"Stakeholder commentary ({m['comment_count']} notes reviewed) reads as broadly {tone}.")

    lines.append("Key drivers: " + " ".join(reasons))
    return " ".join(lines)


def enrich_with_llm(ph: ProjectHealth):
    """Optional: use the Claude API to turn the structured signals into a
    sharper executive narrative. No-ops gracefully if no API key / SDK."""
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return ph
    try:
        import anthropic
    except ImportError:
        return ph
    try:
        client = anthropic.Anthropic(api_key=api_key)
        prompt = f"""You are a PMO analyst. Rewrite the following structured project
health signals into a crisp, 3-4 sentence plain-English executive summary.
Do not invent facts not present below. Do not change the RAG rating.

Project: {ph.project_name}
RAG: {ph.rag}
Composite score: {ph.composite_score}/100
Metrics: {json.dumps(ph.metrics, default=str)}
Rule-based reasons: {ph.reasons}
"""
        resp = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=400,
            messages=[{"role": "user", "content": prompt}],
        )
        text = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
        if text:
            ph.narrative = text
    except Exception as e:
        ph.data_quality_notes.append(f"LLM narrative enrichment skipped due to error: {e}")
    return ph


# ---------------------------------------------------------------------------
# Report writers
# ---------------------------------------------------------------------------

RAG_EMOJI = {"Red": "\U0001F534", "Amber": "\U0001F7E0", "Green": "\U0001F7E2"}


def safe_name(name):
    return re.sub(r"[^A-Za-z0-9_-]+", "_", name or "project").strip("_")[:60]


def write_markdown(ph: ProjectHealth, outdir):
    path = os.path.join(outdir, f"{safe_name(ph.project_name)}_health_{ph.report_date}.md")
    m = ph.metrics
    with open(path, "w", encoding="utf-8") as f:
        f.write("# Weekly Project Health Report\n\n")
        f.write(f"**Project:** {ph.project_name}  \n")
        f.write(f"**Project Manager:** {ph.project_manager}  \n")
        f.write(f"**Report Date:** {ph.report_date}  \n")
        f.write(f"**Status:** {RAG_EMOJI.get(ph.rag,'')} **{ph.rag}**  (composite score {ph.composite_score}/100)\n\n")
        f.write("## Executive Summary\n\n")
        f.write(ph.narrative + "\n\n")
        f.write("## Score Breakdown\n\n")
        f.write("| Dimension | Weight | Score /100 |\n|---|---|---|\n")
        for k, w in WEIGHTS.items():
            f.write(f"| {k.replace('_',' ').title()} | {int(w*100)}% | {ph.scores[k]} |\n")
        f.write("\n## Key Drivers\n\n")
        for r in ph.reasons:
            f.write(f"- {r}\n")
        f.write("\n## Underlying Metrics\n\n")
        f.write(f"- Tasks: {m['total_tasks']} total -- {json.dumps(m['status_counts'])}\n")
        if m["pct_complete"] is not None:
            f.write(f"- % Complete: {m['pct_complete']*100:.0f}%")
            if m["pct_time_elapsed"] is not None:
                f.write(f" vs. {m['pct_time_elapsed']*100:.0f}% of timeline elapsed")
            f.write("\n")
        f.write(f"- Task-level schedule health flags: {m['health_counts']}\n")
        f.write(f"- Overdue & incomplete tasks: {m['overdue_incomplete_count']} (critical-path: {m['critical_overdue_count']})\n")
        f.write(f"- At-risk flagged: {m['at_risk_flagged']}, On hold: {m['on_hold_flagged']}\n")
        f.write(f"- Average task schedule variance: {m['avg_variance_days']} days\n")
        f.write(f"- Stakeholder sentiment ratio (positive share of scanned comments): {m['sentiment_ratio']}\n")
        if m["source_schedule_health"]:
            f.write(f"- Source tool's own Schedule Health tag (for comparison): {m['source_schedule_health']}\n")
        if ph.data_quality_notes:
            f.write("\n## Data Quality Notes\n\n")
            for n in ph.data_quality_notes:
                f.write(f"- {n}\n")
    return path


def write_json(ph: ProjectHealth, outdir):
    path = os.path.join(outdir, f"{safe_name(ph.project_name)}_health_{ph.report_date}.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(asdict(ph), f, indent=2, default=str)
    return path


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Project Health Reporting Agent")
    ap.add_argument("files", nargs="+", help="Path(s) or glob(s) to project plan .xlsx files")
    ap.add_argument("--outdir", default="outputs", help="Directory to write reports to")
    ap.add_argument("--json-only", action="store_true", help="Skip Markdown report generation")
    ap.add_argument("--use-llm", action="store_true", help="Use Claude API to sharpen the narrative (requires ANTHROPIC_API_KEY)")
    args = ap.parse_args()

    filepaths = []
    for pattern in args.files:
        filepaths.extend(glob.glob(pattern))
    filepaths = sorted(set(filepaths))
    if not filepaths:
        print("No files matched.", file=sys.stderr)
        sys.exit(1)

    os.makedirs(args.outdir, exist_ok=True)
    results = []
    for fp in filepaths:
        print(f"Analyzing {fp} ...")
        try:
            ph = analyze(fp)
        except Exception as e:
            print(f"  FAILED: {e}", file=sys.stderr)
            continue
        if args.use_llm:
            ph = enrich_with_llm(ph)
        jpath = write_json(ph, args.outdir)
        print(f"  -> {jpath}  [{ph.rag}, score {ph.composite_score}]")
        if not args.json_only:
            mpath = write_markdown(ph, args.outdir)
            print(f"  -> {mpath}")
        results.append(ph)

    # Portfolio roll-up, useful for the monthly synthesis step
    roll = os.path.join(args.outdir, "portfolio_rollup.json")
    with open(roll, "w", encoding="utf-8") as f:
        json.dump([asdict(r) for r in results], f, indent=2, default=str)
    print(f"Portfolio roll-up -> {roll}")


if __name__ == "__main__":
    main()

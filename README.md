# Project Health Reporting Agent

Automated RAG (Red/Amber/Green) health reporting for Professional Services
projects, built from real Smartsheet-style project plan exports. Read
`RAG_Methodology.docx` first for the one-page scoring framework — this README
covers how the agent implements it and why it's built this way.

## What's in this folder

```
agent.py                    Phase 2: the working agent (run this)
app.py                      Streamlit web app front-end for agent.py (see README_STREAMLIT.md)
RAG_Methodology.docx        Phase 1: one-page scoring framework
build_methodology_docx.js   Source script that generates the methodology doc
sample_data/                The two sample project plans provided
outputs/                    Sample weekly outputs (JSON + Markdown) for each project
executive_deck.pptx         Phase 3: monthly synthesis presentation (5-7 slides)
.github/workflows/weekly-report.yml   Bonus: weekly schedule via GitHub Actions
requirements.txt
README.md                   This file
README_STREAMLIT.md         How to run / deploy the Streamlit app
```

## Quick start

```bash
pip install -r requirements.txt
python agent.py sample_data/*.xlsx --outdir outputs
```

Each `.xlsx` produces two files in `outputs/`:
- `<Project>_health_<date>.json` — structured record (RAG, composite score,
  per-dimension scores, raw metrics, reasons) for dashboards / historical tracking
- `<Project>_health_<date>.md` — a plain-English report a PM or VP can read directly

A `portfolio_rollup.json` combining every project in the run is also written —
that's the input Phase 3's synthesis step consumes.

Optional flags:
- `--json-only` — skip Markdown generation (useful in CI)
- `--use-llm` — sharpen the narrative paragraph using the Claude API
  (requires `ANTHROPIC_API_KEY` in the environment; without it the agent
  still runs fine using its built-in template-based narrative)

## Design decisions

**Rule-based scoring core, optional LLM polish.** The RAG rating and every
number behind it comes from deterministic rules (see the methodology doc),
not a model call. That means: the same file always produces the same
rating, a PM can audit *exactly* why a project is Red, and the agent has
zero dependency on an API key to function. The Claude API is used, when
available, purely to smooth the prose of the executive summary — it's
explicitly instructed not to invent facts or change the rating.

**Built from the real column structure, not a fixed schema.** The two
sample files use different sheet names and slightly different column sets
(e.g. one has a `Level` column and a pre-computed `RAG` column, the other
doesn't). The agent reads headers dynamically and works off whatever
columns are present; anything missing is skipped and logged rather than
crashing the run. This matters because PMs export from a shared PMO tool
template that drifts slightly project to project — a brittle fixed-schema
parser would break on the first edge case.

**Messy-data handling is a first-class feature, not an afterthought.**
The source exports contain `#UNPARSEABLE` cells (broken Smartsheet
formulas), blank Summary sheets, dates mixed with text, and a `Variance`
column that mixes `"-2d"`, `"0"`, and blank. The agent normalizes all of
these, and every time it falls back to a derived value (e.g., computing
% Complete from task status counts because the Summary sheet cell was
blank) it logs that fallback in a **Data Quality Notes** section on the
report, so the reader knows which numbers are directly sourced vs.
inferred.

**Normalized by project size.** Blocker and overdue counts are expressed
as *proportions* of the task list, not raw counts, so a 30-task plan and a
500-task plan are judged on a comparable basis rather than the bigger plan
being unfairly penalized for having more absolute tasks.

**The agent's rating is reported *alongside* the source tool's own tag,
not instead of it.** Both sample files already carry a `Schedule Health`
column maintained by the PM. Rather than silently overriding that, the
agent surfaces both, so discrepancies are visible. In the sample data this
caught something real: the Titan project is tagged **Green** in the source
tool, but its own Summary sheet separately flags **"At Risk: High,"** and
72% of its currently active tasks (In Progress / On Hold) have slipped 5+
days against baseline. The agent rates it **Amber** and shows the
reasoning — this is exactly the kind of "quiet drift" leadership wants
surfaced before it becomes a Red.

**Stakeholder sentiment is a transparent keyword scan, not a black-box NLP
model.** With no CSAT/survey data source, a trained sentiment model would
add complexity without adding real signal quality, and would be much
harder for a PM to challenge or trust. A keyword-based ratio over the
Comments log is auditable: you can see exactly which phrases pushed the
score, and it degrades gracefully to "neutral" when there's no comment data
at all (as in one of the two samples).

## Phase 3: Monthly synthesis

`executive_deck.pptx` is generated from `outputs/portfolio_rollup.json`
across both sample projects and focuses on **portfolio-level** patterns —
where both projects show the same underlying risk shape (active-task
slippage outrunning what the source PM tool's own status tag suggests) —
rather than just restating each project's individual report. In a
real monthly run with more projects, the same synthesis step would scale
directly: point it at a folder of weekly JSON outputs and it re-aggregates.

## Weekly reporting -- covered

The assignment's "sample weekly outputs for each project plan" deliverable
is the `outputs/` folder: one JSON + one Markdown report per project
(`Zycus_-_UniSan_..._health_2026-07-08.md` and
`Zycus_-_Titan_..._health_2026-07-08.md`), representing what the agent
produces on a given run. The optional weekly-schedule bonus is also
implemented -- see the next section.

## Bonus: weekly schedule

`.github/workflows/weekly-report.yml` runs `agent.py` every Monday morning
against everything in `sample_data/`, uploading the `outputs/` folder as a
build artifact. To point it at a live source (e.g., a Smartsheet export
landing in a shared drive), swap the checkout step for a fetch step and
keep the rest as-is. Equivalently, a local cron entry works:

```
0 6 * * 1 cd /path/to/project_health_agent && python3 agent.py "sample_data/*.xlsx" --outdir outputs
```

## Known limitations / next steps

- No true budget/cost data was present in the source files — Budget Burn is
  a schedule-based proxy, clearly labeled everywhere it appears. Wiring in
  real actuals-vs-plan financials would let that dimension use real burn
  rate instead.
- Sentiment analysis is keyword-based; swapping in an LLM-based sentiment
  pass (already stubbed via `enrich_with_llm`) would catch nuance the
  keyword list misses, at the cost of losing some auditability.
- Only two sample projects were available, so the "trend across projects"
  story in the deck is necessarily thin — the underlying rollup format is
  built to scale to a full portfolio without changes.
## Questions you can ask to the Agent

"Why is UniSan rated Red?"
"What's the schedule variance on Titan?"
"How many critical-path tasks are overdue?"
"What does the source PM tool say vs. what your analysis says?"
"What should I escalate first this week?"
"Is Titan's sentiment trending positive or negative?"
"What's the % complete vs. time elapsed for each project?"
"Which dimension is dragging down UniSan's score the most?"
const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
        WidthType, ShadingType, BorderStyle, AlignmentType } = require("docx");
const fs = require("fs");

const NAVY = "1E2761";
const GREY = "595959";

function h(text, level) {
  return new Paragraph({ heading: level, spacing: { before: 160, after: 80 }, children: [new TextRun({ text, bold: true, color: NAVY })] });
}
function p(text, opts = {}) {
  return new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text, size: 20, ...opts })] });
}
function bullet(text) {
  return new Paragraph({ text, bullet: { level: 0 }, spacing: { after: 40 }, });
}

function cell(text, opts = {}) {
  return new TableCell({
    width: opts.width ? { size: opts.width, type: WidthType.DXA } : undefined,
    shading: opts.header ? { type: ShadingType.CLEAR, fill: NAVY } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({
      children: [new TextRun({ text, bold: !!opts.header, color: opts.header ? "FFFFFF" : "000000", size: 18 })]
    })]
  });
}

const weightsRows = [
  ["Dimension", "Weight", "What it measures", "Primary data signals used"],
  ["Schedule Adherence", "35%", "Is actual progress keeping pace with elapsed time, and is currently active work slipping against baseline?", "% Complete vs. % of timeline elapsed; task-level Variance (baseline vs. actual) for In Progress / On Hold tasks"],
  ["Milestone / Phase Health", "20%", "Are phases and tasks trending off-track, and how much work is overdue?", "Source Schedule Health flags (Red/Yellow/Green) per task; count of tasks past End Date and still incomplete, normalized by plan size"],
  ["Blockers & Risk Flags", "20%", "Are there explicit blockers, on-hold items, or critical-path delays right now?", "At Risk? flag, On Hold? flag, Critical? + overdue combination, share of active tasks slipping ≥5 days"],
  ["Stakeholder Sentiment", "15%", "What is the tone of the latest PM/stakeholder commentary?", "Keyword scan of the Comments log and Status Comment fields (positive vs. negative language ratio)"],
  ["Budget Burn (proxy)", "10%", "Is delivery effort pacing consistent with the schedule? (No cost/budget data was present in the source files, so this is a schedule-based proxy, not true financial burn.)", "Ratio of % Complete to % time elapsed"],
];

const ragRows = [
  ["Composite Score", "RAG", "Meaning"],
  ["≥ 80 / 100", "Green", "On track. No material intervention needed."],
  ["60–79 / 100", "Amber", "Caution. Monitor closely; some signals need attention this cycle."],
  ["< 60 / 100", "Red", "At risk. Requires active management / escalation."],
];

const doc = new Document({
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 720, bottom: 720, left: 900, right: 900 } } },
    children: [
      new Paragraph({ children: [new TextRun({ text: "Project Health RAG Methodology", bold: true, size: 32, color: NAVY })] }),
      new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: "One-page reference \u2014 Professional Services Project Health Reporting Agent", italics: true, size: 18, color: GREY })] }),

      h("1. Approach", HeadingLevel.HEADING_2),
      p("Each project's plan export is scored across five weighted dimensions (0\u2013100 each). The weighted composite maps to a RAG status. The scoring is fully rule-based and deterministic \u2014 the same input always produces the same output \u2014 so results are auditable and explainable, not a black box. An optional LLM pass (Claude) can rephrase the computed signals into sharper prose, but it never changes the underlying score or RAG rating."),

      h("2. Scoring Dimensions & Weights", HeadingLevel.HEADING_2),
      new Table({
        width: { size: 9800, type: WidthType.DXA },
        columnWidths: [2200, 900, 3600, 3100],
        rows: weightsRows.map((r, i) => new TableRow({
          children: [
            cell(r[0], { header: i === 0, width: 2200 }),
            cell(r[1], { header: i === 0, width: 900 }),
            cell(r[2], { header: i === 0, width: 3600 }),
            cell(r[3], { header: i === 0, width: 3100 }),
          ]
        })),
      }),

      h("3. RAG Thresholds", HeadingLevel.HEADING_2),
      new Table({
        width: { size: 9800, type: WidthType.DXA },
        columnWidths: [2400, 1400, 6000],
        rows: ragRows.map((r, i) => new TableRow({
          children: [
            cell(r[0], { header: i === 0, width: 2400 }),
            cell(r[1], { header: i === 0, width: 1400 }),
            cell(r[2], { header: i === 0, width: 6000 }),
          ]
        })),
      }),

      h("4. Override Rules", HeadingLevel.HEADING_2),
      p("Some conditions are serious enough to override the composite score, because a single severe signal shouldn't get averaged away by otherwise-healthy dimensions:", {}),
      bullet("Any incomplete, overdue critical-path task upgrades the floor to at least Amber."),
      bullet("If \u226515% of tasks are flagged Red for schedule health, the project is forced to Red."),
      bullet("If actual progress trails the expected time-based pace by 20 points or more, the project is forced to Red."),

      h("5. Key Assumptions & Data Handling", HeadingLevel.HEADING_2),
      bullet("No cost, budget, or hours-burned data existed in the source exports, so \u201cBudget Burn\u201d is a schedule-based proxy (delivery pace vs. time elapsed), clearly labeled as such in every report \u2014 not a substitute for real financial tracking."),
      bullet("Baseline-vs-actual Variance on tasks already marked Completed is treated as historical drift, not a live risk signal; only In Progress / On Hold tasks' variance feeds the \u201ccurrently slipping\u201d metric."),
      bullet("Stakeholder sentiment is a transparent keyword-based proxy over the Comments log and Status Comment fields, not a trained NLP sentiment model \u2014 chosen so the reasoning stays auditable and inspectable by a PM."),
      bullet("Overdue-task and blocker counts are normalized by project size (task count) so a 30-task plan and a 500-task plan are scored on a comparable basis."),
      bullet("Cells such as \u201c#UNPARSEABLE\u201d, blank dates, or mixed variance formats (\u201c-2d\u201d vs. \u201c-2\u201d vs. blank) are treated as missing data, not errors; the agent falls back to derivable alternatives (e.g., deriving % Complete from task status counts if the Summary sheet is blank) and logs every fallback used in a \u201cData Quality Notes\u201d section on the report so a reader knows exactly which numbers are directly sourced vs. inferred."),
      bullet("The agent's independent RAG rating is reported alongside the source tool's own Schedule Health tag (where present) so discrepancies \u2014 e.g., a project tagged \u201cGreen\u201d by the PM tool but showing high At-Risk flags and slipping active tasks \u2014 are surfaced explicitly rather than silently overwritten."),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => fs.writeFileSync("RAG_Methodology.docx", buf));

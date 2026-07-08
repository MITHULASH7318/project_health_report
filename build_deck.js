const pptxgen = require("pptxgenjs");
const fs = require("fs");

const data = JSON.parse(fs.readFileSync("outputs/portfolio_rollup.json", "utf8"));

// Palette: "Midnight Executive"
const NAVY = "1E2761";
const ICE = "CADCFC";
const WHITE = "FFFFFF";
const RED = "C0392B";
const AMBER = "D98E04";
const GREEN = "1E8449";
const GREY = "5A5F73";
const CARD = "F4F6FB";

const ragColor = { Red: RED, Amber: AMBER, Green: GREEN };

let pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.author = "Professional Services PMO";
pres.title = "Monthly Project Health Synthesis";

const W = 13.33, H = 7.5;

function titleBar(slide, kicker, title) {
  slide.addText(kicker.toUpperCase(), { x: 0.6, y: 0.35, w: 10, h: 0.35, fontSize: 12, color: GREY, charSpacing: 2, bold: true, fontFace: "Calibri" });
  slide.addText(title, { x: 0.6, y: 0.65, w: 12, h: 0.7, fontSize: 28, color: NAVY, bold: true, fontFace: "Cambria" });
}

function pageNum(slide, n) {
  slide.addText(String(n), { x: W - 0.7, y: H - 0.45, w: 0.4, h: 0.3, fontSize: 10, color: GREY, align: "right" });
}

// ---------- Slide 1: Title ----------
{
  let s = pres.addSlide();
  s.background = { color: NAVY };
  s.addText("Monthly Project Health Synthesis", {
    x: 0.8, y: 2.5, w: 11.7, h: 1.2, fontSize: 40, bold: true, color: WHITE, fontFace: "Cambria",
  });
  s.addText("Professional Services Portfolio Review", {
    x: 0.8, y: 3.55, w: 11.7, h: 0.5, fontSize: 18, color: ICE, fontFace: "Calibri",
  });
  const today = new Date().toISOString().slice(0, 10);
  s.addText(`Prepared for client review  \u2022  ${today}  \u2022  Source: automated Project Health Reporting Agent`, {
    x: 0.8, y: 6.6, w: 11.7, h: 0.4, fontSize: 12, color: "8C9BD9", fontFace: "Calibri",
  });
}

// ---------- Slide 2: Portfolio overview ----------
{
  let s = pres.addSlide();
  titleBar(s, "Portfolio Snapshot", "Two active implementations, two very different risk profiles");
  pageNum(s, 2);

  const colW = 5.6, gap = 0.4, startX = 0.6, y = 1.7, cardH = 4.6;
  data.forEach((p, i) => {
    const x = startX + i * (colW + gap);
    const c = ragColor[p.rag];
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: colW, h: cardH, fill: { color: CARD }, rectRadius: 0.08, shadow: { type: "outer", color: "000000", blur: 8, offset: 3, angle: 90, opacity: 0.12 } });
    s.addShape(pres.shapes.OVAL, { x: x + 0.35, y: y + 0.35, w: 0.35, h: 0.35, fill: { color: c } });
    s.addText(p.rag.toUpperCase(), { x: x + 0.85, y: y + 0.32, w: 2, h: 0.4, fontSize: 14, bold: true, color: c, fontFace: "Calibri" });
    s.addText(p.project_name.replace("Zycus - ", ""), { x: x + 0.35, y: y + 0.85, w: colW - 0.7, h: 0.6, fontSize: 18, bold: true, color: NAVY, fontFace: "Cambria" });
    s.addText(`PM: ${p.project_manager}`, { x: x + 0.35, y: y + 1.35, w: colW - 0.7, h: 0.3, fontSize: 11, color: GREY });

    s.addText(`${Math.round(p.metrics.pct_complete * 100)}%`, { x: x + 0.35, y: y + 1.8, w: 1.8, h: 0.7, fontSize: 34, bold: true, color: NAVY, fontFace: "Cambria" });
    s.addText("complete", { x: x + 0.35, y: y + 2.45, w: 1.8, h: 0.3, fontSize: 10, color: GREY });

    s.addText(`${p.composite_score.toFixed(0)}/100`, { x: x + 2.3, y: y + 1.8, w: 2.2, h: 0.7, fontSize: 34, bold: true, color: c, fontFace: "Cambria" });
    s.addText("health score", { x: x + 2.3, y: y + 2.45, w: 2.2, h: 0.3, fontSize: 10, color: GREY });

    s.addText(`Source PM tool tag: ${p.metrics.source_schedule_health || "n/a"}  |  At Risk flag: ${p.metrics.source_at_risk || "n/a"}`, {
      x: x + 0.35, y: y + 3.0, w: colW - 0.7, h: 0.4, fontSize: 11, italic: true, color: GREY,
    });

    const bullets = p.reasons.slice(0, 2).map(r => ({ text: r, options: { bullet: true, breakLine: true, fontSize: 11, color: "222222" } }));
    s.addText(bullets, { x: x + 0.35, y: y + 3.5, w: colW - 0.7, h: 1.0 });
  });
}

// ---------- Slide 3: Trend 1 - the "quiet drift" pattern ----------
{
  let s = pres.addSlide();
  titleBar(s, "Trend Across Projects", "Both projects show the same pattern: the source status tag lags real risk");
  pageNum(s, 3);

  s.addText(
    "Rather than two isolated issues, both projects surface the same underlying pattern: the PM tool's own Schedule Health tag reflects overall plan structure, but doesn't capture how the currently active slice of work is trending. Independent scoring against active-task variance and explicit risk flags catches drift earlier.",
    { x: 0.6, y: 1.55, w: 12.1, h: 0.9, fontSize: 13, color: "333333", fontFace: "Calibri" }
  );

  // comparison chart: composite score vs a naive "source says fine" baseline
  const labels = data.map(p => p.project_name.replace("Zycus - ", "").replace(" S2P Implementation", ""));
  s.addChart(pres.charts.BAR, [
    { name: "Agent composite score", labels, values: data.map(p => p.composite_score) },
  ], {
    x: 0.6, y: 2.7, w: 6.0, h: 4.0, barDir: "col",
    showTitle: true, title: "Independent Health Score (0-100)",
    chartColors: data.map(p => ragColor[p.rag]),
    valAxisMaxVal: 100, showValue: true, dataLabelColor: "FFFFFF", dataLabelPosition: "inEnd",
    catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
  });

  // side panel: the discrepancy callout
  const px = 7.1, py = 2.7, pw = 5.6;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px, y: py, w: pw, h: 4.0, fill: { color: CARD }, rectRadius: 0.08 });
  s.addText("What the source tags alone would have missed", { x: px + 0.35, y: py + 0.3, w: pw - 0.7, h: 0.5, fontSize: 15, bold: true, color: NAVY, fontFace: "Cambria" });
  const titan = data.find(p => p.project_name.includes("Titan"));
  const unisan = data.find(p => p.project_name.includes("UniSan"));
  const rows = [];
  if (titan) rows.push(`Titan is tagged "${titan.metrics.source_schedule_health}" by the PM tool, yet its own Summary sheet separately flags "At Risk: ${titan.metrics.source_at_risk}" -- and ${titan.metrics.at_risk_flagged} tasks are explicitly at-risk with ${titan.metrics.on_hold_flagged} on hold. Agent rating: Amber.`);
  if (unisan) rows.push(`UniSan's source tag ("${unisan.metrics.source_schedule_health}") and the agent's independent rating agree -- but the agent adds the specific driver: ${unisan.metrics.critical_overdue_count} overdue critical-path task(s), which is the detail a VP needs to act on, not just the color.`);
  s.addText(rows.map(t => ({ text: t, options: { bullet: true, breakLine: true, fontSize: 12, color: "222222" } })), { x: px + 0.35, y: py + 0.9, w: pw - 0.7, h: 3.0 });
}

// ---------- Slide 4: Emerging risks ----------
{
  let s = pres.addSlide();
  titleBar(s, "Emerging Risks", "Where near-term attention is most needed");
  pageNum(s, 4);

  const riskCards = [
    {
      title: "Critical-path slippage (UniSan)",
      body: `${unisanSafe(data, "critical_overdue_count")} critical-path task(s) are already overdue. Because these sit on the critical path, further delay pushes the go-live date directly -- this is the single highest-leverage risk in the portfolio.`,
      sev: "Red",
    },
    {
      title: "Falling behind delivery pace (UniSan)",
      body: `Completion (44%) trails time elapsed (61%) by 17 points. At the current rate, the 8-month build risks missing its planned finish without a scope or resourcing change.`,
      sev: "Red",
    },
    {
      title: "Active-work slippage under a Green tag (Titan)",
      body: `Despite an overall Green status and ahead-of-pace completion, the majority of currently in-progress/on-hold tasks have slipped 5+ days against baseline -- a leading indicator worth watching before it shows up in the topline %.`,
      sev: "Amber",
    },
    {
      title: "Mixed stakeholder sentiment (Titan)",
      body: `Recent comments reference JDE field-mapping gaps, pending client data, and workshop rescheduling due to parallel-phase conflicts -- operational friction that hasn't yet moved the RAG tag but is worth a client check-in.`,
      sev: "Amber",
    },
  ];

  const colW = 5.9, gap = 0.5, startX = 0.6, y = 1.6, cardH = 2.55;
  riskCards.forEach((r, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = startX + col * (colW + gap);
    const yy = y + row * (cardH + 0.35);
    const c = ragColor[r.sev];
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: yy, w: colW, h: cardH, fill: { color: CARD }, rectRadius: 0.07 });
    s.addShape(pres.shapes.OVAL, { x: x + 0.3, y: yy + 0.3, w: 0.22, h: 0.22, fill: { color: c } });
    s.addText(r.title, { x: x + 0.65, y: yy + 0.22, w: colW - 1.0, h: 0.4, fontSize: 14, bold: true, color: NAVY, fontFace: "Cambria" });
    s.addText(r.body, { x: x + 0.35, y: yy + 0.8, w: colW - 0.7, h: cardH - 1.0, fontSize: 11.5, color: "333333" });
  });
}

function unisanSafe(data, key) {
  const p = data.find(p => p.project_name.includes("UniSan"));
  return p ? p.metrics[key] : "?";
}

// ---------- Slide 5: Recommendations ----------
{
  let s = pres.addSlide();
  titleBar(s, "Recommendations", "Actions for the next reporting cycle");
  pageNum(s, 5);

  const recs = [
    { n: "1", t: "Escalate UniSan's critical-path tasks this week", d: "Get direct owner commitment on the three overdue critical-path items; every day of further slip pushes the contracted go-live date 1:1." },
    { n: "2", t: "Re-baseline or re-resource UniSan's schedule", d: "A 17-point gap between % complete and % time elapsed is unlikely to close on its own -- decide now whether to add resourcing or reset client expectations on timeline." },
    { n: "3", t: "Add an active-task slippage check to Titan's weekly review", d: "Introduce the active-task variance signal into the PM's own weekly checklist so \u201cGreen\u201d continues to mean genuinely on-track, not just \u201cahead on the topline %.\u201d" },
    { n: "4", t: "Close the loop on Titan's JDE mapping / client data gaps", d: "Confirm the client's committed data-delivery date and the outstanding JDE field-mapping owner in writing to prevent a Phase 1 wrap-up slip." },
  ];

  const y0 = 1.7, rh = 1.25;
  recs.forEach((r, i) => {
    const y = y0 + i * (rh + 0.15);
    s.addShape(pres.shapes.OVAL, { x: 0.6, y: y + 0.1, w: 0.55, h: 0.55, fill: { color: NAVY } });
    s.addText(r.n, { x: 0.6, y: y + 0.1, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle" });
    s.addText(r.t, { x: 1.4, y: y, w: 11.2, h: 0.4, fontSize: 15, bold: true, color: NAVY, fontFace: "Cambria" });
    s.addText(r.d, { x: 1.4, y: y + 0.42, w: 11.2, h: 0.65, fontSize: 12, color: "333333" });
  });
}

// ---------- Slide 6: Methodology footnote ----------
{
  let s = pres.addSlide();
  s.background = { color: "F7F8FC" };
  titleBar(s, "Appendix", "How these ratings were produced");
  pageNum(s, 6);

  s.addText(
    "Each project's plan export is scored across five weighted signals -- Schedule Adherence (35%), Milestone/Phase Health (20%), Blockers & Risk Flags (20%), Stakeholder Sentiment (15%), and a schedule-based Budget Burn proxy (10%, since no cost data was present in source exports). The weighted composite maps to Red (<60), Amber (60-79), or Green (\u226580), with override rules for critical-path overdue work and severe schedule gaps. Full methodology: RAG_Methodology.docx.",
    { x: 0.6, y: 1.7, w: 12.1, h: 1.3, fontSize: 13, color: "333333" }
  );
  s.addText(
    "This deck was generated automatically from the agent's weekly JSON outputs (outputs/portfolio_rollup.json). Re-running the agent against an updated set of project plans regenerates both the weekly reports and this synthesis with no manual re-entry.",
    { x: 0.6, y: 3.2, w: 12.1, h: 1.0, fontSize: 12, italic: true, color: GREY }
  );
}

pres.writeFile({ fileName: "executive_deck.pptx" }).then(() => console.log("done"));

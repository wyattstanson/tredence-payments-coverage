/*
 * Tredence — Payments Coverage Briefing Memo
 * Cover document for the deliverables package
 * Calibri, US Letter, navy + gold accents (consistent with the dockets)
 */

const docx = require("docx");
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Header, Footer, PageNumber, BorderStyle, ShadingType,
  Table, TableRow, TableCell, WidthType, TableLayoutType,
  PageOrientation, PageNumberSeparator, LevelFormat,
  TabStopPosition, TabStopType, ExternalHyperlink,
} = docx;

// =================== STYLE TOKENS ===================
const COLORS = {
  navy:    "0E2A4E",
  navyLt:  "1B4F8C",
  gold:    "B8893A",
  goldLt:  "F2E2C0",
  ink:     "1F2937",
  grey:    "475569",
  greyLt:  "94A3B8",
  iceLt:   "E8EFFC",
  ice:     "CADCFC",
  white:   "FFFFFF",
  divider: "C8CFE0",
};
const FONT = "Calibri";

// =================== HELPERS ===================
const tr = (text, opts = {}) => new TextRun({ text, font: FONT, ...opts });

const para = (children, opts = {}) => new Paragraph({
  children: Array.isArray(children) ? children : [children],
  spacing: { before: 80, after: 80, line: 280 },
  ...opts,
});

const spacer = (h = 100) => new Paragraph({ children: [tr("")], spacing: { before: h, after: 0 } });

function h1(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 30, color: COLORS.navy })],
    spacing: { before: 360, after: 120 },
    border: { bottom: { color: COLORS.gold, size: 8, style: BorderStyle.SINGLE, space: 4 } },
  });
}
function h2(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 24, color: COLORS.navy })],
    spacing: { before: 240, after: 100 },
  });
}
function h3(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 21, color: COLORS.navyLt })],
    spacing: { before: 180, after: 80 },
  });
}
function body(text, opts = {}) {
  return new Paragraph({
    children: [tr(text, { size: 20, color: COLORS.ink, ...opts })],
    spacing: { before: 60, after: 60, line: 290 },
    alignment: AlignmentType.JUSTIFIED,
  });
}
function bullet(runs, level = 0) {
  return new Paragraph({
    children: Array.isArray(runs) ? runs : [tr(runs, { size: 20, color: COLORS.ink })],
    spacing: { before: 40, after: 40, line: 280 },
    bullet: { level },
    indent: { left: 360 + level * 360, hanging: 200 },
  });
}
function eyebrow(text) {
  return new Paragraph({
    children: [tr(text.toUpperCase(), { bold: true, size: 16, color: COLORS.gold, characterSpacing: 40 })],
    spacing: { before: 200, after: 60 },
  });
}

// callout box (single-row table with thick left border)
function callout(textRuns, fill = COLORS.iceLt, accent = COLORS.navy) {
  return new Table({
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 9360, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, color: "auto", fill },
            borders: {
              top:    { style: BorderStyle.SINGLE, size: 4,  color: accent },
              bottom: { style: BorderStyle.SINGLE, size: 4,  color: accent },
              right:  { style: BorderStyle.SINGLE, size: 4,  color: accent },
              left:   { style: BorderStyle.SINGLE, size: 18, color: accent },
            },
            margins: { top: 160, bottom: 160, left: 240, right: 240 },
            children: textRuns.map(r => new Paragraph({
              children: [tr(r, { size: 20, color: COLORS.ink })],
              spacing: { before: 40, after: 40, line: 280 },
            })),
          }),
        ],
      }),
    ],
    layout: TableLayoutType.FIXED,
    width: { size: 9360, type: WidthType.DXA },
  });
}

// data table with header + body rows
function dataTable(headerCells, rows, colWidths) {
  const totalW = colWidths.reduce((a, b) => a + b, 0);
  // header
  const headerRow = new TableRow({
    tableHeader: true,
    children: headerCells.map((h, i) => new TableCell({
      width: { size: colWidths[i], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: COLORS.navy },
      margins: { top: 100, bottom: 100, left: 120, right: 120 },
      children: [new Paragraph({
        children: [tr(h, { bold: true, size: 18, color: COLORS.white })],
        spacing: { before: 0, after: 0 },
      })],
    })),
  });
  // body
  const bodyRows = rows.map((row, ri) => new TableRow({
    children: row.map((cell, ci) => new TableCell({
      width: { size: colWidths[ci], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: ri % 2 === 0 ? COLORS.white : COLORS.iceLt },
      margins: { top: 100, bottom: 100, left: 120, right: 120 },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 2, color: COLORS.divider },
        bottom: { style: BorderStyle.SINGLE, size: 2, color: COLORS.divider },
        left: { style: BorderStyle.NONE, size: 0, color: COLORS.divider },
        right: { style: BorderStyle.NONE, size: 0, color: COLORS.divider },
      },
      children: [new Paragraph({
        children: [tr(String(cell), { size: 18, color: ci === 0 ? COLORS.navy : COLORS.ink, bold: ci === 0 })],
        spacing: { before: 0, after: 0, line: 260 },
      })],
    })),
  }));
  return new Table({
    rows: [headerRow, ...bodyRows],
    layout: TableLayoutType.FIXED,
    width: { size: totalW, type: WidthType.DXA },
  });
}

// =================== CONTENT ===================
const content = [];

// COVER PAGE BLOCK
content.push(new Paragraph({
  children: [tr("BRIEFING MEMO", { bold: true, size: 18, color: COLORS.gold, characterSpacing: 60 })],
  spacing: { before: 2000, after: 80 },
}));
content.push(new Paragraph({
  children: [tr("US Payments Coverage", { bold: true, size: 56, color: COLORS.navy })],
  spacing: { before: 200, after: 0 },
}));
content.push(new Paragraph({
  children: [tr("Account dockets, market POV, and pursuit prioritisation for Visa, Mastercard and Fiserv", { italic: true, size: 26, color: COLORS.grey })],
  spacing: { before: 100, after: 600 },
}));
// horizontal accent line
content.push(new Paragraph({
  children: [tr("")],
  border: { bottom: { color: COLORS.gold, size: 16, style: BorderStyle.SINGLE, space: 4 } },
  spacing: { before: 0, after: 200 },
}));

content.push(callout([
  "This memo is the cover document for the payments coverage package. It explains what was researched, what is in each deliverable, and how to use the materials when briefing a client team or internal leadership.",
  "",
  "Recommended order of use: read this memo first (10 minutes), then skim the deck (15 minutes), then open the account docket for whichever name you are walking into next. The scoring workbook is for internal prioritisation only and should not leave the firm.",
], COLORS.iceLt, COLORS.navy));

content.push(new Paragraph({
  children: [
    tr("Prepared by  ", { size: 18, color: COLORS.grey }),
    tr("Tredence AI Engineering", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 800, after: 60 },
}));
content.push(new Paragraph({
  children: [
    tr("For  ", { size: 18, color: COLORS.grey }),
    tr("Internal coverage leadership — BFSI / Payments", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 0, after: 60 },
}));
content.push(new Paragraph({
  children: [
    tr("Status  ", { size: 18, color: COLORS.grey }),
    tr("Working draft — circulate within the deal team", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 0, after: 60 },
}));

// Force page break
content.push(new Paragraph({ children: [tr("")], pageBreakBefore: true }));

// =================== SECTION 1: EXECUTIVE SUMMARY ===================
content.push(h1("1.  Executive summary"));

content.push(body("The US payments industry is the largest single technology buying centre inside BFSI: a US$13B software market in 2025 growing to US$28.7B by 2030 (16.71% CAGR), sitting on top of US$46.85T of global payment volume. Three accounts — Visa, Mastercard and Fiserv — concentrate a disproportionate share of the addressable spend, and all three have published 2025 strategy commitments that map directly onto Tredence's existing capabilities in data engineering, GenAI, MLOps, agentic AI and customer experience."));

content.push(body("The package that accompanies this memo gives the coverage team everything needed to walk in informed: company-specific dockets for each of the three accounts, a 15-slide industry point of view that frames the market for client conversations, and an internal scoring workbook that prioritises pursuit. The synthesis below names the top three takeaways."));

content.push(h3("Three takeaways"));
content.push(bullet([
  tr("Mastercard is the strongest near-term fit (", { size: 20, color: COLORS.ink }),
  tr("weighted score 4.35/5", { size: 20, bold: true, color: COLORS.navy }),
  tr("). Services revenue grew 25% in Q3 FY2025, the Recorded Future acquisition closed in December 2024 and is now packaged as Mastercard Threat Intelligence, and the firm has a public Microsoft alliance for agentic commerce. The buying centre — President Services & Solutions — has a recognisable budget and a stated productisation mandate. Tredence's GenAI BFSI assets fit cleanly.", { size: 20, color: COLORS.ink }),
]));
content.push(bullet([
  tr("Fiserv has the highest first-year ACV ceiling (", { size: 20, color: COLORS.ink }),
  tr("US$6–10M indicative", { size: 20, bold: true, color: COLORS.navy }),
  tr(") and the longest sales cycle. The \"One Fiserv\" action plan announced in Q3 FY2025 — alongside a new CEO (Mike Lyons), incoming CFO (Takis Georgakopoulos) and reset guidance — creates a partner-procurement window that does not stay open long. The angle is operational AI applied to Merchant Solutions (Clover, Carat, Commerce Hub) and Financial Solutions cores.", { size: 20, color: COLORS.ink }),
]));
content.push(bullet([
  tr("Visa is the highest-prestige, lowest-velocity target. The Pismo acquisition (US$1B, January 2024) is a multi-year integration programme; Visa Intelligent Commerce (April 2025) and the Trusted Agent Protocol (October 2025, 10+ partners including Anthropic and Microsoft) define the agentic-commerce frontier. Tredence's MLOps and lakehouse work are the right ", { size: 20, color: COLORS.ink }),
  tr("first transaction", { size: 20, italic: true, color: COLORS.navy }),
  tr("; expect long procurement.", { size: 20, color: COLORS.ink }),
]));

content.push(spacer(120));
content.push(callout([
  "Bottom line: Pursue Mastercard for revenue this fiscal year, build a multi-quarter motion at Fiserv to capture the \"One Fiserv\" reset, and invest in a relationship at Visa with realistic Year-1 expectations. The full ranking, with weighted criteria, is in the accompanying scoring workbook.",
], COLORS.goldLt, COLORS.gold));

// =================== SECTION 2: WHAT'S IN THE PACKAGE ===================
content.push(h1("2.  What is in the package"));

content.push(body("The package contains five files. The list below is in the order you should open them. The Briefing Memo (this document) belongs at the top of any client handover folder; the deck is the artefact you walk a client team through; the dockets are the internal back-up that should not leave the firm without redaction; the scoring workbook is for the coverage team only."));

const fileRows = [
  ["1. Briefing Memo (this doc)",     "Cover document framing the package, summary of takeaways, suggested use", "Internal + client (redacted)"],
  ["2. US Payments Industry Deck",    "15-slide POV: market size, rails, regulation, AI & engineering use cases", "Client-shareable"],
  ["3. Visa Account Docket",          "Company, organisation, strategy, stack, AI use cases, Tredence opportunity", "Internal only"],
  ["4. Mastercard Account Docket",    "Same structure, Mastercard-specific", "Internal only"],
  ["5. Fiserv Account Docket",        "Same structure, Fiserv-specific", "Internal only"],
  ["6. Account Scoring Matrix",       "Excel workbook — weighted rubric across 7 dimensions, recommended workstreams per account", "Internal only"],
];
content.push(dataTable(["File", "Purpose", "Audience"], fileRows, [3000, 4800, 2160]));

content.push(spacer(120));
content.push(h3("How the package was put together"));
content.push(body("Every fact in the dockets and the deck is sourced from primary disclosures: SEC filings (10-K, 10-Q, 8-K and proxy statements), earnings transcripts, official press releases, and structural-data publications (Federal Reserve Payments Study, Nacha statistics, The Clearing House RTP reports, CFPB rule texts). Where a quantitative claim originated in a secondary source — Mordor Intelligence on US payments software, Nilson Report on card volumes and fraud loss — the source is named on-slide and in the appendix. Nothing in the package is from an analyst note that the firm does not subscribe to, and nothing is speculative beyond what each company has itself made public."));
content.push(body("The dockets follow a consistent structure across all three names so they can be read side by side. Every section is written in the language a Tredence partner would use in a meeting — direct claims, evidence-backed, no padding."));

// =================== SECTION 3: HOW TO USE IT IN A MEETING ===================
content.push(h1("3.  How to use the materials"));

content.push(h2("3.1  For a first-time meeting with a Visa, Mastercard or Fiserv buyer"));
content.push(body("Walk in with the relevant account docket read end-to-end the day before. The order Tredence partners have found works best in a 30-minute first meeting is:"));
content.push(bullet("Open with the macro insight from the deck (one slide — slide 2 or slide 7) to establish context, not to teach."));
content.push(bullet("Pivot to a specific programme inside the buyer's organisation (named in section C and section E of the docket) and ask one question about it."));
content.push(bullet("Land the Tredence point of view on that programme using the language from section F of the docket."));
content.push(bullet("Reserve the last 5 minutes for an explicit ask — usually a 60-minute follow-up with the technical owner the buyer would route to."));

content.push(h2("3.2  For an internal pursuit review"));
content.push(body("The scoring workbook is the structured artefact for internal review meetings. Open the Scorecard tab to compare the three accounts on the seven weighted dimensions; open the Workstreams tab for the recommended lead engagement per account and its indicative Year-1 ACV; open the Rubric tab if anyone questions a score."));
content.push(callout([
  "Tip: the scoring is intentionally explicit so it can be argued with. If a senior reviewer disagrees with a weight or a score, change it in the script (account_scorer.py) and re-run; the workbook will regenerate. The weights sum to 1.0 and the script enforces this.",
], COLORS.iceLt, COLORS.gold));

content.push(h2("3.3  For a client-shareable artefact"));
content.push(body("The 15-slide deck is the only file in this package designed for external distribution. It contains no Tredence pricing, no individual buyer names, and no commercial terms. The account dockets and the scoring workbook are explicitly marked internal. If a client asks for the deck after a meeting, send the PPTX directly (do not export to PDF — the slides are editable charts that the client will appreciate being able to copy out)."));

// =================== SECTION 4: THE MARKET — ONE-PAGE SUMMARY ===================
content.push(h1("4.  The market in one page"));

content.push(body("This section is a condensed reading of the deck — enough to brief someone who has not yet had time to read it."));

content.push(h3("Size and shape"));
content.push(body("The US payments software market is US$13B in 2025 and forecast at US$28.7B by 2030 (16.71% CAGR, Mordor Intelligence). The underlying flows are larger by orders of magnitude — US$46.85T of global payment volume in 2025 (forecast) and US$19.6T of US card purchase volume in 2023 (Nilson). The economics are paid in fees: interchange, assessment, processor and acquirer fees combine to ~1.5–3.5% of US card volume, producing a multi-hundred-billion-dollar annual fee pool."));

content.push(h3("Rails"));
content.push(body("Seven rails carry US payments. Cards drive revenue. ACH (US$42.5T in 2024, Nacha) moves the volume. Wire (Fedwire) moves the value. RTP and FedNow are the disruption story — RTP processed US$246B in 2024, and TCH raised the per-transaction cap to US$10M in February 2025; FedNow matched that cap in November 2025 with more than 1,200 participating institutions. Zelle processed more than US$1T across 1,700 banks. BNPL and wallets are the embedded-finance story and a separate buying centre."));

content.push(h3("Pressure"));
content.push(body("Five forces are reshaping the industry in parallel: real-time fraud (RTP & FedNow open the surface area), regulation (PCI-DSS v4.0 effective March 2025, CFPB Section 1033 finalised October 2024 and now in reconsideration, the Visa-Mastercard interchange settlement rejected in June 2024), agentic commerce (Visa Trusted Agent Protocol, Mastercard Agent Pay), open banking (data portability shifts data leverage from issuers to aggregators), and margin compression for processors. The unifying response in every case is production-grade AI on production-grade data infrastructure — Tredence's core sale."));

content.push(h3("Where AI is already deployed"));
const aiDeployments = [
  ["Fraud / risk",        "Mastercard DI Pro (GenAI, 2x faster), Recorded Future / MC Threat Intelligence, Visa Account Attack Intelligence, Featurespace ARIC, Fiserv AI Risk Lab"],
  ["Customer experience", "Personalisation, CLV, next-best-action and RM copilots — at every top-10 issuer; networks productising via their Services arms"],
  ["Operations",          "Disputes case-handler agents, AML triage, reconciliation root-cause, KYB / merchant onboarding"],
  ["Agentic commerce",    "Visa Trusted Agent Protocol (Oct 2025, 10+ partners), Mastercard Agent Pay + Agentic Tokens (Nov 2025 US, early 2026 global)"],
  ["Data infrastructure", "Databricks adoption confirmed at Visa and Mastercard; AWS for Fiserv Clover / Finxact / Commerce Hub; multi-cloud across the board"],
];
content.push(dataTable(["Domain", "What is named in public disclosures"], aiDeployments, [2400, 7560]));

// =================== SECTION 5: ACCOUNT-LEVEL SNAPSHOTS ===================
content.push(h1("5.  Account-level snapshots"));

content.push(body("Each docket contains the full account narrative. The pages below are the elevator versions — enough to brief a partner on the way to a meeting."));

content.push(h2("5.1  Visa Inc."));
content.push(h3("Headline"));
content.push(body("World's largest payments network by transaction count. FY2025 net revenue US$40.0B (+11%), 258B processed transactions, 901M per day. CEO Ryan McInerney; President Technology Rajat Taneja; CFO Chris Suh; Chief Product & Strategy Officer Jack Forestell. Three growth engines: Consumer Payments, New Flows, and Value-Added Services — VAS grew to US$3.2B in Q1 FY2026, up 33% year-over-year."));
content.push(h3("Strategic moves to know"));
content.push(bullet("Pismo (US$1B, closed January 2024) — cloud-native issuer processing platform; multi-year integration into Visa's stack."));
content.push(bullet("Featurespace (closed 2025) — behavioural fraud AI, integrated into Visa risk products."));
content.push(bullet("Visa Intelligent Commerce (April 2025) and Trusted Agent Protocol (October 2025, 10+ partners) — the agentic-commerce framework."));
content.push(bullet("Stated US$12B+ technology investment over the next five years."));
content.push(h3("Stack signals"));
content.push(body("VisaNet proprietary core, Databricks and Snowflake for analytics, Kafka for streaming, AWS for Pismo cloud-native components, legacy Hadoop in places."));
content.push(h3("Tredence opening"));
content.push(callout([
  "Lead workstream: Pismo integration data engineering and MLOps standardisation. Indicative Year-1 ACV US$2.5–4.0M. Expect a 9–12 month procurement cycle; tier-1 reference value is high. Best entry point is via the Technology org (Rajat Taneja's organisation) or VAS productisation work under Jack Forestell.",
], COLORS.iceLt, COLORS.navyLt));

content.push(h2("5.2  Mastercard Inc."));
content.push(h3("Headline"));
content.push(body("Second-largest US payment network and the most aggressive on services productisation. Q3 FY2025 net revenue US$8.6B (+17%); Services & Solutions growth +25%; payment network growth +12%. CEO Michael Miebach; CFO Sachin Mehra; President Operations & Technology Ed McLaughlin; Chief Services Officer Craig Vosburg; EVP Security Solutions Johan Gerber; President Data & Services Raj Seshadri. ~2,000 data scientists employed."));
content.push(h3("Strategic moves to know"));
content.push(bullet("Recorded Future (US$2.65B, closed December 2024) — packaged as Mastercard Threat Intelligence, launched at Money20/20 October 2025."));
content.push(bullet("Mastercard Agent Pay + Agentic Tokens — all US cardholders by November 2025, global rollout early 2026 alongside the Microsoft alliance."));
content.push(bullet("Decision Intelligence Pro (GenAI-enhanced) detects compromised cards 2× faster (October 2024)."));
content.push(bullet("Acquired subsidiaries delivering services: Brighterion (2017, fraud AI), Ekata (2021, US$850M, identity), Vocalink (2017, real-time), Finicity (2020, US$825M, open banking), Aiia, Dynamic Yield, CipherTrace, RiskRecon, Test & Learn (APT)."));
content.push(h3("Stack signals"));
content.push(body("Databricks confirmed at scale (publicly disclosed 80% query-time reduction and 70% storage reduction via Delta Lake migration). Tokenisation: ~40% of Mastercard transactions are tokenised."));
content.push(h3("Tredence opening"));
content.push(callout([
  "Lead workstream: GenAI productisation inside Mastercard Services & Solutions. Indicative Year-1 ACV US$2.5–4.0M. Mastercard is the highest-fit account in the package; the services organisation is the most receptive buying centre, and the Microsoft alliance is a tailwind for any vendor that can show fast integration. Tredence's GenAI BFSI library is the right opening artefact.",
], COLORS.goldLt, COLORS.gold));

content.push(h2("5.3  Fiserv Inc."));
content.push(h3("Headline"));
content.push(body("Largest US merchant acquirer and one of the two dominant issuer processors. FY2024 revenue US$20.46B (+7%). New CEO Mike Lyons (mid-2025, ex-PNC President); Chair Doyle Simons; incoming CFO Takis Georgakopoulos. Frank Bisignano departed to become US Commissioner of Social Security. Two operating segments: Merchant Solutions (Clover, Carat, Commerce Hub; US$200B+ volume across 40 countries) and Financial Solutions (Finxact cloud-native core, DNA legacy core at 3,200+ FIs, Premier, Signature, Cleartouch, CardHub/Optis/FirstVision issuer processing, CheckFree, STAR/Accel debit networks, VisionPLUS)."));
content.push(h3("Strategic moves to know"));
content.push(bullet("\"One Fiserv\" action plan launched at Q3 FY2025 alongside reset guidance — Q3 organic +1%; Merchant +5%; Financial -3%."));
content.push(bullet("Microsoft AI collaboration announced 2025; Clover Assistant rolled out 2025; FIUSD stablecoin programme; TD Bank Canadian merchant acquisition October 2025."));
content.push(bullet("New CEO + incoming CFO + reset guidance = procurement window. Vendors who arrive with diagnosed problems and pre-built artefacts will be the ones in next year's budgets."));
content.push(h3("Stack signals"));
content.push(body("AWS primary for Clover, Finxact and Commerce Hub. Hadoop, Snowflake and Databricks coexist across legacy cores. Multiple cores running in parallel — DNA, Premier, Signature, Cleartouch — creates a sustained data-engineering programme inside the firm."));
content.push(h3("Tredence opening"));
content.push(callout([
  "Lead workstream: operational AI programme inside \"One Fiserv\" — disputes, AML, merchant onboarding, reconciliation. Indicative Year-1 ACV US$3.0–5.0M. The highest ACV ceiling in the package and the longest sales cycle. The leadership reset is the single largest reason this account moves in 2026.",
], COLORS.iceLt, COLORS.navyLt));

// =================== SECTION 6: TREDENCE FIT MAP ===================
content.push(h1("6.  Tredence capability map"));

content.push(body("Tredence does not need a payments-specific story invented from scratch. The capabilities below already deliver in BFSI; the work is to map each to a named programme inside Visa, Mastercard or Fiserv and lead with that specificity."));

const capRows = [
  ["Data Engineering",        "Databricks Elite",     "Fraud feature stores, lakehouse migrations, streaming pipelines for RTP and FedNow"],
  ["Generative AI for BFSI",  "Pre-built copilots",   "RM copilots, KYB document insights, disclosure generation, dispute-letter agents"],
  ["MLOps",                   "Model-risk-ready",     "Lifecycle, drift, challenger-champion, SR 11-7 governance for fraud and CLV models"],
  ["Next-Gen AI / Agentic",   "Causal + agentic",     "AML triage agents, case-handler agents, reconciliation root-cause agents"],
  ["Customer Experience",     "CX activation",        "Personalisation, next-best-action, CLV, churn — productised, not bespoke"],
  ["Industry context",        "Further Advisory",     "Further Advisory (now part of Tredence) brings sector-specific advisory weight to first meetings"],
];
content.push(dataTable(["Tredence capability", "Positioning tag", "Where it shows up in a payments deal"], capRows, [2600, 2400, 4960]));

// =================== SECTION 7: NEXT STEPS ===================
content.push(h1("7.  Recommended next steps"));

content.push(h3("This week"));
content.push(bullet("Walk the partner through this memo and the deck (30 minutes)."));
content.push(bullet("Confirm coverage ownership for each of the three names and assign a named partner-in-charge."));
content.push(bullet("Identify one named champion inside Mastercard Services and request a 30-minute introductory meeting."));

content.push(h3("This month"));
content.push(bullet("Build a one-page pursuit plan per account using section 5 of this memo as the spine."));
content.push(bullet("Run a dry-run pitch with internal reviewers; pressure-test the scoring with anyone who has worked the account previously."));
content.push(bullet("Stand up a Slack channel per account for ongoing news-tracking — earnings calls, 8-K filings, leadership moves all move the scoring."));

content.push(h3("This quarter"));
content.push(bullet("Land a first paid statement-of-work at Mastercard (target Year-1 ACV US$2.5–4.0M)."));
content.push(bullet("Open at least one funded discovery at Fiserv tied to the \"One Fiserv\" operational AI programme."));
content.push(bullet("Position a multi-year MLOps / lakehouse opportunity at Visa, targeting Pismo integration milestones."));

content.push(spacer(120));
content.push(callout([
  "Reminder on what this package is not: it is not a forecast, a commitment, or a deal sheet. It is a pursuit-readiness document. Every number marked \"indicative\" is exactly that — a planning assumption derived from public scope, comparable engagements, and analyst-tier reasoning. Anything that becomes a commercial commitment will be re-priced inside the standard Tredence pricing process.",
], COLORS.iceLt, COLORS.grey));

// =================== SECTION 8: SOURCES ===================
content.push(h1("8.  Sources and methodology"));

content.push(body("Every claim of fact in this memo and the underlying dockets is traceable to one of the following primary or secondary sources. Where Tredence-internal benchmarks have been used (productivity uplifts, capability tags), those are labelled \"Tredence benchmark\" in the dockets so the partner can disclose accordingly."));

content.push(h3("Primary sources"));
content.push(bullet("Visa Inc. Form 10-K for fiscal year ended September 30 2025, and subsequent 10-Q filings."));
content.push(bullet("Mastercard Inc. Form 10-Q for the third quarter of fiscal year 2025, Investor Day presentations 2024 and 2025."));
content.push(bullet("Fiserv Inc. Form 10-K for fiscal year 2024 and Q3 FY2025 earnings release and supplemental schedules."));
content.push(bullet("Federal Reserve Payments Study 2025."));
content.push(bullet("Nacha 2024 Year-End ACH Volume and Value Statistics."));
content.push(bullet("The Clearing House RTP Network Statistics 2024–25."));
content.push(bullet("Consumer Financial Protection Bureau Final Rule Section 1033 (October 2024), and Advance Notice of Proposed Rulemaking (August 2025)."));
content.push(bullet("Earnings call transcripts and 8-K filings, Visa, Mastercard and Fiserv, January 2025 through November 2025."));
content.push(bullet("Company press releases on the named acquisitions and product launches identified in the dockets."));

content.push(h3("Secondary sources"));
content.push(bullet("Mordor Intelligence — US Payments Software Market 2025."));
content.push(bullet("Nilson Report 2024–25 — card purchase volume and fraud loss data."));
content.push(bullet("Tredence capability documentation — service-line descriptions, BFSI case studies, partnership disclosures."));

content.push(h3("Methodology"));
content.push(body("The account-scoring model uses seven dimensions: Near-Term Demand, Capability Fit, Tech-Stack Alignment, Displacement Difficulty, Decision Speed, Strategic Visibility, and Year-1 ACV Upside. Weights are assigned by the coverage lead and sum to 1.0; the script enforces this. Each account is scored 1–5 on each dimension. The weighted score is the sum of weight × score across dimensions. The rubric is documented in the Rubric tab of the workbook so it can be audited and re-weighted."));

content.push(spacer(200));
// Final closing line
content.push(new Paragraph({
  children: [
    tr("Prepared by Tredence AI Engineering   •   ", { size: 16, color: COLORS.greyLt }),
    tr("Internal use", { size: 16, color: COLORS.navy, bold: true }),
  ],
  alignment: AlignmentType.CENTER,
  spacing: { before: 400, after: 80 },
  border: { top: { color: COLORS.gold, size: 4, style: BorderStyle.SINGLE, space: 4 } },
}));

// =================== DOCUMENT ASSEMBLY ===================
const doc = new Document({
  creator: "Tredence AI Engineering",
  title: "US Payments Coverage — Briefing Memo",
  description: "Cover document for the payments coverage package",
  styles: {
    default: {
      document: { run: { font: FONT, size: 20, color: COLORS.ink } },
    },
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840, orientation: PageOrientation.PORTRAIT },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080, header: 540, footer: 540 },
      },
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              tr("BRIEFING MEMO  /  US PAYMENTS COVERAGE", {
                size: 16, bold: true, color: COLORS.navy, characterSpacing: 30,
              }),
            ],
            border: { bottom: { color: COLORS.gold, size: 4, style: BorderStyle.SINGLE, space: 2 } },
          }),
        ],
      }),
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { top: { color: COLORS.divider, size: 2, style: BorderStyle.SINGLE, space: 2 } },
            children: [
              tr("Tredence — Internal   /   ", { size: 16, color: COLORS.greyLt }),
              tr("Page ", { size: 16, color: COLORS.grey }),
              new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: COLORS.navy, bold: true }),
              tr(" of ", { size: 16, color: COLORS.grey }),
              new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: COLORS.navy, bold: true }),
            ],
          }),
        ],
      }),
    },
    children: content,
  }],
});

Packer.toBuffer(doc).then(buf => {
  const outDir = "outputs";
  if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
  fs.writeFileSync(`${outDir}/Payments_Coverage_Briefing_Memo.docx`, buf);
  console.log("Wrote Payments_Coverage_Briefing_Memo.docx");
}).catch(err => { console.error(err); process.exit(1); });

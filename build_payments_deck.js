/*
 * US Payments Industry — AI & Engineering Use Cases Deck
 * 15 slides, widescreen 13.333 x 7.5, Midnight Executive palette
 */

const PptxGenJS = require("pptxgenjs");
const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5

pres.title = "US Payments Industry — AI & Engineering Use Cases";
pres.author = "Tredence AI Engineering";

// =================== PALETTE & TYPE SYSTEM ===================
const C = {
  navy:      "1E2761",   // primary
  navyDk:    "131A47",   // deeper
  ice:       "CADCFC",   // supporting cool
  iceLt:     "E8EFFC",   // very light
  gold:      "D4A24C",   // accent (emphasis only)
  goldLt:    "F2E2C0",
  white:     "FFFFFF",
  ink:       "1F2937",   // body text
  grey:      "475569",   // secondary text
  greyLt:    "94A3B8",
  bg:        "F7F8FB",   // slide bg
  divider:   "C8CFE0",
  green:     "10B981",
  amber:     "F59E0B",
  red:       "DC2626",
};

const T = {
  // type ramp
  hero:    { fontFace: "Calibri", fontSize: 40, bold: true,  color: C.navy },
  heroLg:  { fontFace: "Calibri", fontSize: 54, bold: true,  color: C.navy },
  h1:      { fontFace: "Calibri", fontSize: 28, bold: true,  color: C.navy },
  h2:      { fontFace: "Calibri", fontSize: 22, bold: true,  color: C.navy },
  h3:      { fontFace: "Calibri", fontSize: 16, bold: true,  color: C.navy },
  eyebrow: { fontFace: "Calibri", fontSize: 11, bold: true,  color: C.gold,    charSpacing: 2 },
  body:    { fontFace: "Calibri", fontSize: 12, color: C.ink },
  bodySm:  { fontFace: "Calibri", fontSize: 10, color: C.grey },
  footer:  { fontFace: "Calibri", fontSize:  9, color: C.greyLt },
  stat:    { fontFace: "Calibri", fontSize: 36, bold: true,  color: C.navy },
  statLg:  { fontFace: "Calibri", fontSize: 44, bold: true,  color: C.navy },
  statLabel:{fontFace: "Calibri", fontSize: 11, color: C.grey, charSpacing: 1 },
};

// helper to deep-clone option objects (pptxgenjs mutates)
const O = (obj) => JSON.parse(JSON.stringify(obj));

// shadow factory
const shadow = () => ({ type: "outer", color: "1E2761", opacity: 0.15, blur: 8, offset: 3, angle: 45 });

// =================== MASTER ELEMENTS ===================
// We'll manually add a header strip + footer to every content slide via a helper.
function chrome(slide, opts = {}) {
  // page background tint
  slide.background = { color: C.bg };

  // top motif strip (slim navy band)
  slide.addShape("rect", { x: 0, y: 0, w: 13.333, h: 0.18, fill: { color: C.navy }, line: { type: "none" } });
  // gold sliver
  slide.addShape("rect", { x: 0, y: 0.18, w: 4.0, h: 0.04, fill: { color: C.gold }, line: { type: "none" } });

  // eyebrow text (section label, optional)
  if (opts.eyebrow) {
    slide.addText(opts.eyebrow, { x: 0.5, y: 0.32, w: 9, h: 0.3, ...O(T.eyebrow) });
  }
  // page title — h reserved for up to 2 lines at 24pt
  if (opts.title) {
    slide.addText(opts.title, { x: 0.5, y: 0.6, w: 12.3, h: 0.85, fontFace: "Calibri", fontSize: 24, bold: true, color: C.navy, valign: "top" });
  }
  // subtitle / insight headline — moved down to clear two-line titles
  if (opts.insight) {
    slide.addText(opts.insight, { x: 0.5, y: 1.5, w: 12.3, h: 0.45, fontFace: "Calibri", fontSize: 12.5, italic: true, color: C.grey, valign: "top" });
  }

  // footer band (subtle)
  slide.addShape("line", {
    x: 0.5, y: 7.15, w: 12.333, h: 0,
    line: { color: C.divider, width: 0.75 },
  });
  // footer left: project tag
  slide.addText("Tredence  /  US Payments — AI & Engineering Use Cases", {
    x: 0.5, y: 7.2, w: 8, h: 0.25, ...O(T.footer),
  });
  // footer right: page number
  if (opts.page) {
    slide.addText(String(opts.page), {
      x: 12.5, y: 7.2, w: 0.4, h: 0.25, align: "right", ...O(T.footer), color: C.navy, bold: true,
    });
  }
}

// helper: stat card
function statCard(slide, x, y, w, h, value, label, opts = {}) {
  slide.addShape("rect", {
    x, y, w, h,
    fill: { color: opts.fill || C.white },
    line: { color: opts.border || C.divider, width: 0.75 },
  });
  // left accent bar
  slide.addShape("rect", {
    x, y, w: 0.08, h,
    fill: { color: opts.accent || C.gold },
    line: { type: "none" },
  });
  slide.addText(value, {
    x: x + 0.25, y: y + 0.15, w: w - 0.35, h: h * 0.45,
    fontFace: "Calibri", fontSize: opts.valueSize || 28, bold: true, color: C.navy,
    valign: "middle",
  });
  slide.addText(label, {
    x: x + 0.25, y: y + h * 0.55, w: w - 0.35, h: h * 0.4,
    fontFace: "Calibri", fontSize: opts.labelSize || 10, color: C.grey,
    valign: "top",
  });
}

// helper: bullet-like text panel
function panel(slide, x, y, w, h, title, items, opts = {}) {
  slide.addShape("rect", { x, y, w, h, fill: { color: opts.fill || C.white }, line: { color: C.divider, width: 0.5 } });
  // top accent
  slide.addShape("rect", { x, y, w, h: 0.06, fill: { color: opts.accent || C.navy }, line: { type: "none" } });
  if (title) {
    slide.addText(title, {
      x: x + 0.2, y: y + 0.12, w: w - 0.3, h: 0.4,
      fontFace: "Calibri", fontSize: 14, bold: true, color: C.navy,
    });
  }
  if (items && items.length) {
    const txt = items.map(it => ({
      text: it,
      options: { fontFace: "Calibri", fontSize: 11, color: C.ink, bullet: { code: "25A0" }, paraSpaceAfter: 4 },
    }));
    slide.addText(txt, {
      x: x + 0.2, y: y + 0.55, w: w - 0.3, h: h - 0.65,
      valign: "top",
    });
  }
}

// =================================================================
// SLIDE 1 — TITLE
// =================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.navy };

  // background grid motif (subtle dot rows)
  for (let r = 0; r < 4; r++) {
    for (let c = 0; c < 18; c++) {
      s.addShape("ellipse", {
        x: 0.5 + c * 0.7, y: 5.6 + r * 0.35, w: 0.06, h: 0.06,
        fill: { color: C.ice }, line: { type: "none" },
      });
    }
  }

  // top gold sliver
  s.addShape("rect", { x: 0, y: 0, w: 4.0, h: 0.08, fill: { color: C.gold }, line: { type: "none" } });

  // eyebrow
  s.addText("TREDENCE  /  AI ENGINEERING POINT OF VIEW", {
    x: 0.7, y: 0.7, w: 12, h: 0.4,
    fontFace: "Calibri", fontSize: 12, bold: true, color: C.gold, charSpacing: 3,
  });

  // big title
  s.addText("How the US Payment Industry Works", {
    x: 0.7, y: 1.7, w: 12, h: 1.2,
    fontFace: "Calibri", fontSize: 48, bold: true, color: C.white,
  });
  s.addText("— and the AI & Engineering Use Cases Reshaping It", {
    x: 0.7, y: 2.85, w: 12, h: 0.8,
    fontFace: "Calibri", fontSize: 28, color: C.ice, italic: true,
  });

  // accent line
  s.addShape("line", {
    x: 0.7, y: 4.0, w: 2.0, h: 0,
    line: { color: C.gold, width: 3 },
  });

  // subtitle context
  s.addText("A perspective for Tredence client teams — built from FY2025 disclosures of Visa, Mastercard and Fiserv, Federal Reserve and CFPB filings, and primary research on the rails powering ~$46.8T of global payment volume.", {
    x: 0.7, y: 4.2, w: 11.5, h: 1.2,
    fontFace: "Calibri", fontSize: 14, color: C.ice, lineSpacingMultiple: 1.3,
  });

  // bottom bar
  s.addShape("rect", { x: 0, y: 7.2, w: 13.333, h: 0.3, fill: { color: C.navyDk }, line: { type: "none" } });
  s.addText("Prepared by Tredence AI Engineering   •   For internal use", {
    x: 0.7, y: 7.22, w: 8, h: 0.26,
    fontFace: "Calibri", fontSize: 10, color: C.ice, valign: "middle",
  });
  s.addText("01 / 15", {
    x: 11.8, y: 7.22, w: 1.2, h: 0.26, align: "right",
    fontFace: "Calibri", fontSize: 10, bold: true, color: C.gold, valign: "middle",
  });
}

// =================================================================
// SLIDE 2 — MARKET SIZE
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "MARKET SIZE  /  WHERE THE MONEY IS",
    title: "A $46.8 trillion global market — and a US software stack racing to keep up",
    insight: "Payments software-and-services is one of the few segments compounding at >15% on a multi-trillion-dollar base; AI and real-time rails are the largest reasons.",
    page: 2,
  });

  // three big stat cards
  statCard(s, 0.5, 1.95, 4.0, 1.5, "$46.85T", "GLOBAL PAYMENTS VOLUME, 2025 (FORECAST)", { accent: C.gold, valueSize: 32 });
  statCard(s, 4.7, 1.95, 4.0, 1.5, "$13.0B → $28.7B", "US PAYMENTS SOFTWARE MARKET, 2025 → 2030", { accent: C.gold, valueSize: 26 });
  statCard(s, 8.9, 1.95, 4.0, 1.5, "16.71%", "5-YEAR CAGR, US PAYMENTS SOFTWARE", { accent: C.gold, valueSize: 32 });

  // chart: US payments software 2025-2030
  s.addChart(pres.charts.BAR, [
    { name: "US Payments Software ($B)", labels: ["2025", "2026", "2027", "2028", "2029", "2030"], values: [13.0, 15.2, 17.7, 20.7, 24.2, 28.7] },
  ], {
    x: 0.5, y: 3.65, w: 7.5, h: 3.2,
    barDir: "col",
    chartColors: [C.navy],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    plotArea: { fill: { color: C.white } },
    catAxisLabelFontSize: 10, catAxisLabelColor: C.grey, catAxisLabelFontFace: "Calibri",
    valAxisLabelFontSize: 10, valAxisLabelColor: C.grey, valAxisLabelFontFace: "Calibri",
    valGridLine: { color: C.divider, style: "solid", size: 0.5 },
    catGridLine: { style: "none" },
    showTitle: true, title: "US payments software market ($B)", titleFontFace: "Calibri", titleFontSize: 12, titleColor: C.navy,
    showLegend: false,
    showValue: true, dataLabelFontSize: 9, dataLabelColor: C.navy, dataLabelFontFace: "Calibri",
    dataLabelFormatCode: "$#,##0.0",
    barGapWidthPct: 50,
  });

  // right side commentary
  panel(s, 8.3, 3.65, 4.6, 3.2, "What's driving the curve", [
    "Real-time rails (RTP, FedNow) crossed $2T combined volume in 2025",
    "B2B & cross-border digitisation moved from pilot to production",
    "AI value-added services growing 25–33% YoY at the networks",
    "Open banking (CFPB Section 1033) opening new data-mediated flows",
    "Embedded finance & agentic commerce creating new SKUs",
  ], { accent: C.navy });

  // source line
  s.addText("Sources: Mordor Intelligence US Payments Software Market 2025; Visa FY2025 10-K; Mastercard Q3 FY2025 disclosures; Federal Reserve Payments Study 2025.", {
    x: 0.5, y: 6.85, w: 12.3, h: 0.25, ...O(T.bodySm), fontSize: 9,
  });
}

// =================================================================
// SLIDE 3 — MONEY FLOW DIAGRAM
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "PAYMENT FLOW  /  HOW THE MONEY MOVES",
    title: "Six parties touch a single card swipe — each layer is a software opportunity",
    insight: "Every step is a service, a fee, and increasingly an AI inference. The complexity is what makes payments the most software-intense segment of financial services.",
    page: 3,
  });

  // Six-step flow horizontal
  const flowY = 2.8;
  const boxH = 1.5;
  const boxW = 1.85;
  const startX = 0.45;
  const gap = 0.2;
  const steps = [
    { t: "CONSUMER",       sub: "Cardholder / payer",       color: C.navy },
    { t: "MERCHANT",       sub: "POS or e-com checkout",     color: C.navy },
    { t: "ACQUIRER",       sub: "Merchant bank / PSP",       color: C.navy },
    { t: "NETWORK",        sub: "Visa, Mastercard, Disc.",   color: C.gold },
    { t: "ISSUER",         sub: "Cardholder's bank",         color: C.navy },
    { t: "CARDHOLDER A/C", sub: "Funds debited",             color: C.navy },
  ];

  steps.forEach((step, i) => {
    const x = startX + i * (boxW + gap);
    // card
    s.addShape("rect", {
      x, y: flowY, w: boxW, h: boxH,
      fill: { color: C.white },
      line: { color: step.color === C.gold ? C.gold : C.divider, width: step.color === C.gold ? 1.5 : 0.75 },
    });
    // top stripe
    s.addShape("rect", { x, y: flowY, w: boxW, h: 0.18, fill: { color: step.color }, line: { type: "none" } });
    // step number circle
    s.addShape("ellipse", {
      x: x + boxW / 2 - 0.22, y: flowY + 0.3, w: 0.44, h: 0.44,
      fill: { color: step.color }, line: { type: "none" },
    });
    s.addText(String(i + 1), {
      x: x + boxW / 2 - 0.22, y: flowY + 0.3, w: 0.44, h: 0.44,
      fontFace: "Calibri", fontSize: 16, bold: true, color: C.white,
      align: "center", valign: "middle",
    });
    // title
    s.addText(step.t, {
      x: x + 0.05, y: flowY + 0.82, w: boxW - 0.1, h: 0.3,
      fontFace: "Calibri", fontSize: 11, bold: true, color: C.navy, align: "center",
    });
    // subtitle
    s.addText(step.sub, {
      x: x + 0.05, y: flowY + 1.12, w: boxW - 0.1, h: 0.32,
      fontFace: "Calibri", fontSize: 9, color: C.grey, align: "center",
    });
    // arrow connector
    if (i < steps.length - 1) {
      s.addShape("rightTriangle", {
        x: x + boxW + 0.02, y: flowY + boxH / 2 - 0.08,
        w: 0.16, h: 0.16,
        fill: { color: C.gold }, line: { type: "none" },
        rotate: 90,
      });
    }
  });

  // Authorization / Clearing / Settlement annotation
  s.addShape("rect", { x: 0.45, y: 4.6, w: 12.45, h: 0.6, fill: { color: C.iceLt }, line: { color: C.ice, width: 0.5 } });
  s.addText([
    { text: "AUTHORIZATION ", options: { fontFace: "Calibri", fontSize: 11, bold: true, color: C.navy } },
    { text: "(milliseconds, real-time)   →   ", options: { fontFace: "Calibri", fontSize: 10, color: C.grey } },
    { text: "CLEARING ", options: { fontFace: "Calibri", fontSize: 11, bold: true, color: C.navy } },
    { text: "(net positions calculated)   →   ", options: { fontFace: "Calibri", fontSize: 10, color: C.grey } },
    { text: "SETTLEMENT ", options: { fontFace: "Calibri", fontSize: 11, bold: true, color: C.navy } },
    { text: "(funds transferred, T+1 to T+2)", options: { fontFace: "Calibri", fontSize: 10, color: C.grey } },
  ], { x: 0.55, y: 4.65, w: 12.25, h: 0.5, valign: "middle" });

  // bottom: three insight cards
  const insights = [
    { t: "Fee economics", b: "Interchange + assessment + processor fees ~1.5–3.5% of US card volume; ~$19.6T of US card purchases in 2023 → multi-hundred-billion fee pool." },
    { t: "Where AI lands", b: "Authorization decisioning, fraud screening, risk scoring, disputes, reconciliation — every step is now an inference layer, not just a rule." },
    { t: "Where engineering lands", b: "Real-time pipelines, tokenisation, fraud-feature stores, mainframe→cloud modernisation, API & SDK platforms for merchants and ISVs." },
  ];
  insights.forEach((ins, i) => {
    const x = 0.45 + i * 4.2;
    panel(s, x, 5.4, 4.05, 1.55, ins.t, [ins.b], { accent: i === 1 ? C.gold : C.navy });
  });
}

// =================================================================
// SLIDE 4 — KEY SEGMENTS
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "ECOSYSTEM  /  PARTICIPANTS",
    title: "Six segments, six buying centres — Tredence sells into all of them",
    insight: "Each archetype has a distinct buying centre, tech stack, and AI maturity. A coverage strategy needs an account-by-account playbook, not one-size-fits-all messaging.",
    page: 4,
  });

  const segments = [
    { name: "NETWORKS", examples: "Visa, Mastercard, Discover, AmEx", role: "Set rules, route txns, settle balances", buyer: "President, Tech / Chief Services Officer", ai: "Fraud AI, services productisation, agentic commerce" },
    { name: "ISSUERS", examples: "JPMC, Citi, BofA, Cap One, USB", role: "Card-issuing banks, fund consumer / commercial cards", buyer: "Head of Cards / Risk / Data", ai: "Underwriting, CLV, fraud, dispute automation" },
    { name: "ACQUIRERS / PROCESSORS", examples: "Fiserv, FIS, Global Pmts, Worldpay", role: "Onboard merchants, process card txns", buyer: "Segment Pres, Merchant / Issuer Solutions", ai: "Smart routing, decline-rescue, merchant analytics" },
    { name: "FINTECHS / PSPs", examples: "Stripe, Square, PayPal, Adyen", role: "Embedded-finance, gateway, modern checkout", buyer: "VP Eng / VP Risk / VP Data", ai: "Fraud, identity, marketplaces, AI checkout" },
    { name: "ALT-RAIL OPERATORS", examples: "TCH (RTP), Federal Reserve (FedNow), Zelle", role: "Operate real-time and ACH rails", buyer: "Head of Rail Operations / Risk", ai: "Fraud detection at speed, AML at scale" },
    { name: "INFRA & SECURITY", examples: "Featurespace, RecFut, Brighterion, Pismo", role: "Specialist software/AI, often acquired into networks", buyer: "Product / Eng leadership", ai: "Behavioural AI, threat intel, cloud-native cores" },
  ];

  // 3x2 grid of segment cards
  const cardW = 4.1, cardH = 2.35, startX2 = 0.45, startY2 = 1.85, gapX = 0.18, gapY = 0.18;
  segments.forEach((seg, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const x = startX2 + col * (cardW + gapX);
    const y = startY2 + row * (cardH + gapY);
    s.addShape("rect", { x, y, w: cardW, h: cardH, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    s.addShape("rect", { x, y, w: cardW, h: 0.5, fill: { color: C.navy }, line: { type: "none" } });
    s.addText(seg.name, { x: x + 0.2, y: y + 0.08, w: cardW - 0.3, h: 0.35, fontFace: "Calibri", fontSize: 13, bold: true, color: C.white, valign: "middle" });

    s.addText([
      { text: "Examples: ", options: { fontFace: "Calibri", fontSize: 10, bold: true, color: C.navy } },
      { text: seg.examples, options: { fontFace: "Calibri", fontSize: 10, color: C.ink } },
    ], { x: x + 0.2, y: y + 0.6, w: cardW - 0.3, h: 0.4, valign: "top" });

    s.addText([
      { text: "Role: ",   options: { fontFace: "Calibri", fontSize: 10, bold: true, color: C.navy } },
      { text: seg.role,    options: { fontFace: "Calibri", fontSize: 10, color: C.ink } },
    ], { x: x + 0.2, y: y + 0.97, w: cardW - 0.3, h: 0.4, valign: "top" });

    s.addText([
      { text: "Buyer: ",  options: { fontFace: "Calibri", fontSize: 10, bold: true, color: C.navy } },
      { text: seg.buyer,   options: { fontFace: "Calibri", fontSize: 10, color: C.ink } },
    ], { x: x + 0.2, y: y + 1.36, w: cardW - 0.3, h: 0.4, valign: "top" });

    s.addText([
      { text: "AI hooks: ", options: { fontFace: "Calibri", fontSize: 10, bold: true, color: C.gold } },
      { text: seg.ai,        options: { fontFace: "Calibri", fontSize: 10, color: C.ink, italic: true } },
    ], { x: x + 0.2, y: y + 1.78, w: cardW - 0.3, h: 0.5, valign: "top" });
  });
}

// =================================================================
// SLIDE 5 — RAILS COMPARISON
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "PAYMENT RAILS  /  COMPARATIVE VIEW",
    title: "Seven rails carry US payments — real-time grew >2x in 2025, but ACH still moves $42T",
    insight: "Cards drive revenue; ACH and wires move the dollars; RTP and FedNow are the disruption story. Each rail has a different speed, cost, and AI surface area.",
    page: 5,
  });

  // Table headers
  const cols = [
    { h: "Rail",          x: 0.5,  w: 1.45 },
    { h: "Operator",      x: 1.95, w: 1.7  },
    { h: "Speed",         x: 3.65, w: 1.3  },
    { h: "Reach",         x: 4.95, w: 1.45 },
    { h: "2024–25 Volume",x: 6.4,  w: 1.7  },
    { h: "Typical Cost",  x: 8.1,  w: 1.4  },
    { h: "AI / Eng Surface", x: 9.5, w: 3.4  },
  ];
  const tableY = 1.85;
  const rowH = 0.55;

  // header bar
  s.addShape("rect", { x: 0.45, y: tableY, w: 12.45, h: rowH, fill: { color: C.navy }, line: { type: "none" } });
  cols.forEach(c => {
    s.addText(c.h, { x: c.x, y: tableY, w: c.w, h: rowH, fontFace: "Calibri", fontSize: 11, bold: true, color: C.white, valign: "middle" });
  });

  const rows = [
    ["Card networks",  "Visa / MC / AmEx / Disc", "Seconds (auth)", "Global",                       "$19.6T US 2023",  "1.5–3.5% MDR",    "Fraud AI, tokenisation, real-time decisioning"],
    ["ACH",            "Nacha / Fed / TCH",         "1–3 business days", "All US banks",             "$42.5T (2024)",   "$0.20–0.50/txn",  "B2B AI, reconciliation, fraud screening"],
    ["RTP",            "The Clearing House",        "Seconds, 24/7",     "~70% of DDA accounts",      "$246B (2024)",    "$0.04–0.045",     "Real-time fraud, AML at speed, cap raised to $10M"],
    ["FedNow",         "Federal Reserve",           "Seconds, 24/7",     "1,200+ FIs",                "Growing fast",    "$0.045/txn",      "Same as RTP; cap raised to $10M Nov 2025"],
    ["Wire (Fedwire)", "Federal Reserve",           "Same day",          "Banks and FIs",             "~$1Q (annual)",   "$15–50/txn",      "B2B fraud, sanctions screening"],
    ["Zelle",          "Early Warning Services",    "Minutes",           "1,700 banks, 619M accts",   "$1T+ in 2024",    "Free to consumers", "P2P fraud, scam detection (account opening)"],
    ["BNPL / wallets", "Affirm, Klarna, Apple, PayPal", "Seconds",       "Embedded in checkouts",     "$120B+ US 2024",  "Variable",        "Underwriting AI, fraud, embedded commerce"],
  ];

  rows.forEach((row, i) => {
    const y = tableY + rowH + i * rowH;
    const fill = i % 2 === 0 ? C.white : C.iceLt;
    s.addShape("rect", { x: 0.45, y, w: 12.45, h: rowH, fill: { color: fill }, line: { color: C.divider, width: 0.25 } });
    cols.forEach((c, j) => {
      s.addText(row[j], {
        x: c.x, y, w: c.w, h: rowH,
        fontFace: "Calibri", fontSize: 9.5,
        color: j === 0 ? C.navy : C.ink, bold: j === 0,
        valign: "middle",
      });
    });
  });

  // source line
  s.addText("Sources: Federal Reserve Payments Study 2025; Nacha 2024 ACH statistics; TCH RTP statistics; Nilson Report 2024; company disclosures.", {
    x: 0.5, y: 6.85, w: 12.3, h: 0.25, ...O(T.bodySm), fontSize: 9,
  });
}

// =================================================================
// SLIDE 6 — REGULATION
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "REGULATION  /  TIMELINE",
    title: "Regulation is the agenda-setter — five active workstreams demand engineering work today",
    insight: "Compliance has become a software programme. Every name on this list is a multi-quarter engagement at any meaningful issuer, acquirer, or network.",
    page: 6,
  });

  // five regulation pillars
  const regs = [
    { name: "PCI-DSS v4.0", date: "Effective Mar 2025",   what: "Stricter MFA, scripted page integrity, customised approach. Touches every card-data flow." },
    { name: "Reg E / Reg Z", date: "Ongoing",              what: "Electronic-fund-transfer protections, dispute timelines, BNPL credit disclosures." },
    { name: "CFPB §1033",   date: "Finalized Oct 2024; reconsideration Aug 2025", what: "Open banking. Effective Jan 2025 but stayed; ANPR re-opened scope. Build now, lock later." },
    { name: "Visa-MC Interchange Settlement", date: "Rejected Jun 2024", what: "$30B deal struck down. Merchants pursuing renewed negotiation; CCCA bill pending." },
    { name: "Operation Choke Point 2.0 / AML focus", date: "FinCEN tightening 2024–25", what: "Stronger sanctions screening, beneficial-ownership checks, RTP-speed AML." },
  ];

  const startY = 1.95;
  const cardH = 0.82;
  const gap = 0.08;
  regs.forEach((r, i) => {
    const y = startY + i * (cardH + gap);
    // left date band
    s.addShape("rect", { x: 0.5, y, w: 3.5, h: cardH, fill: { color: C.navy }, line: { type: "none" } });
    s.addText(r.name, { x: 0.65, y: y + 0.06, w: 3.3, h: 0.38, fontFace: "Calibri", fontSize: 12.5, bold: true, color: C.white, valign: "middle" });
    s.addText(r.date, { x: 0.65, y: y + 0.42, w: 3.3, h: 0.36, fontFace: "Calibri", fontSize: 9.5, color: C.ice, valign: "middle", italic: true });
    // body
    s.addShape("rect", { x: 4.0, y, w: 8.9, h: cardH, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    s.addText(r.what, { x: 4.15, y: y + 0.08, w: 8.7, h: cardH - 0.16, fontFace: "Calibri", fontSize: 10.5, color: C.ink, valign: "middle" });
    // gold connector dot
    s.addShape("ellipse", { x: 3.92, y: y + cardH / 2 - 0.1, w: 0.2, h: 0.2, fill: { color: C.gold }, line: { type: "none" } });
  });

  // 5 cards from 1.95 to 1.95 + 5*(0.82+0.08) - 0.08 = 6.45
  s.addShape("rect", { x: 0.5, y: 6.55, w: 12.4, h: 0.55, fill: { color: C.iceLt }, line: { color: C.ice, width: 1 } });
  s.addText([
    { text: "Implication: ", options: { fontFace: "Calibri", fontSize: 11, bold: true, color: C.navy } },
    { text: "every named programme above maps to a Tredence service line — data engineering for PCI scope, GenAI for disclosure generation, MLOps for AML lifecycle, agentic AI for dispute & §1033 data-sharing.", options: { fontFace: "Calibri", fontSize: 11, color: C.ink } },
  ], { x: 0.7, y: 6.58, w: 12.0, h: 0.5, valign: "middle" });
}

// =================================================================
// SLIDE 7 — CHALLENGES & INFLECTION POINTS
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "MACRO  /  INFLECTION POINTS",
    title: "Five pressures are reshaping the industry simultaneously — AI is the unifying response",
    insight: "Few segments face this many simultaneous shifts. The winners will be operators who industrialise AI and engineering at the same speed regulation forces them to.",
    page: 7,
  });

  const challenges = [
    { icon: "1", title: "Fraud at real-time speed",         body: "RTP & FedNow cap raised to $10M; scam losses up 25% YoY; networks investing $11B+ in cybersecurity." },
    { icon: "2", title: "Real-time everywhere",             body: "$2T+ combined RTP+FedNow in 2025; cards still dominant on revenue but losing share of net new flows." },
    { icon: "3", title: "Embedded & agentic commerce",      body: "Visa Trusted Agent Protocol, Mastercard Agent Pay, Stripe Issuing — AI agents become legitimate cardholders." },
    { icon: "4", title: "Open banking & §1033",             body: "Data portability shifts data leverage from issuers to aggregators; build now, optimise post-rule." },
    { icon: "5", title: "Margin compression for processors", body: "Volume growth slowing; processors (Fiserv, FIS) under pressure to drive services revenue and AI productivity." },
  ];

  // 5 vertical pillars
  const pW = 2.4, pH = 4.2, startX3 = 0.5, startY3 = 2.0, gapP = 0.15;
  challenges.forEach((c, i) => {
    const x = startX3 + i * (pW + gapP);
    s.addShape("rect", { x, y: startY3, w: pW, h: pH, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    // numbered top
    s.addShape("rect", { x, y: startY3, w: pW, h: 0.8, fill: { color: i === 2 ? C.gold : C.navy }, line: { type: "none" } });
    s.addText(c.icon, {
      x, y: startY3 + 0.1, w: pW, h: 0.6,
      fontFace: "Calibri", fontSize: 32, bold: true, color: C.white, align: "center", valign: "middle",
    });
    // title
    s.addText(c.title, {
      x: x + 0.15, y: startY3 + 0.95, w: pW - 0.3, h: 1.1,
      fontFace: "Calibri", fontSize: 13, bold: true, color: C.navy, valign: "top",
    });
    // body
    s.addText(c.body, {
      x: x + 0.15, y: startY3 + 2.0, w: pW - 0.3, h: pH - 2.15,
      fontFace: "Calibri", fontSize: 10.5, color: C.ink, valign: "top",
    });
  });

  // bottom synthesis
  s.addShape("rect", { x: 0.5, y: 6.4, w: 12.4, h: 0.75, fill: { color: C.iceLt }, line: { color: C.ice, width: 1 } });
  s.addText([
    { text: "Common thread: ", options: { fontFace: "Calibri", fontSize: 12, bold: true, color: C.navy } },
    { text: "every one of these pressures asks for the same response — production-grade AI on production-grade data infrastructure, deployed under explicit governance. That is squarely a Tredence play.", options: { fontFace: "Calibri", fontSize: 12, color: C.ink } },
  ], { x: 0.7, y: 6.45, w: 12.0, h: 0.65, valign: "middle" });
}

// =================================================================
// SLIDE 8 — AI FOR FRAUD & RISK
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "AI USE CASES  /  FRAUD & RISK",
    title: "Fraud AI is now a $10B+ in-house programme at the networks — and a buying centre we can name today",
    insight: "Three named platforms — DI Pro, VAA, Featurespace — already in production. The opportunity is integration, model risk management, and bringing AI to the long tail of issuers and acquirers.",
    page: 8,
  });

  // chart: Indicative fraud investment (illustrative)
  s.addChart(pres.charts.BAR, [
    { name: "Cybersecurity & fraud investment ($B, cumulative since 2018)",
      labels: ["Mastercard", "Visa", "Fiserv", "Issuer median (top-10)"],
      values: [11.0, 12.0, 3.5, 1.8],
    },
  ], {
    x: 0.5, y: 1.95, w: 6.0, h: 2.7, barDir: "bar",
    chartColors: [C.navy],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    plotArea: { fill: { color: C.white } },
    catAxisLabelFontSize: 10, catAxisLabelColor: C.grey, catAxisLabelFontFace: "Calibri",
    valAxisLabelFontSize: 10, valAxisLabelColor: C.grey, valAxisLabelFontFace: "Calibri",
    valGridLine: { color: C.divider, style: "solid", size: 0.5 },
    catGridLine: { style: "none" },
    showTitle: true, title: "Cybersecurity & fraud-AI investment ($B)", titleFontFace: "Calibri", titleFontSize: 11, titleColor: C.navy,
    showLegend: false,
    showValue: true, dataLabelFontSize: 9, dataLabelColor: C.navy, dataLabelFontFace: "Calibri",
    dataLabelFormatCode: "$#0.0\"B\"",
    barGapWidthPct: 60,
  });

  // right: named platforms
  panel(s, 6.7, 1.95, 6.2, 2.7, "Named platforms in production", [
    "Mastercard Decision Intelligence Pro — GenAI-enhanced; detects compromised cards 2x faster (Oct 2024)",
    "Mastercard Threat Intelligence — Recorded Future stack, launched Oct 2025 at Money20/20",
    "Visa Account Attack Intelligence (VAA) & Featurespace ARIC — behavioural AI, applied across VisaNet",
    "Fiserv AI Risk Lab — fraud and disputes models integrated into Carat and Clover, accelerated via Microsoft alliance",
  ], { accent: C.gold });

  // bottom: where Tredence plays
  panel(s, 0.5, 4.8, 12.4, 2.15, "Where Tredence inserts", [
    "MLOps for fraud-model lifecycle — drift detection, challenger-champion, governance documentation under SR 11-7 and OCC 2011-12",
    "Feature stores & real-time inference platforms for issuer cards portfolios (Databricks Feature Store + low-latency serving)",
    "Synthetic-data programmes for fraud — privacy-preserving augmentation where legitimate volume is the bottleneck",
    "Threat-intelligence enrichment pipelines connecting Recorded Future / Featurespace signals into issuer & acquirer data lakes",
    "Explainability & bias-monitoring layer — table stakes under model-risk and EU AI Act analogues coming to US state law",
  ], { accent: C.navy });
}

// =================================================================
// SLIDE 9 — AI FOR CX
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "AI USE CASES  /  CUSTOMER EXPERIENCE",
    title: "CX is where AI shifts from cost-take-out to revenue — and it's our highest-margin lane",
    insight: "Personalisation, CLV, and next-best-action have moved from data-science decks into core P&L commitments at every issuer over $50B in assets.",
    page: 9,
  });

  // 4 quadrant CX use cases
  const cxItems = [
    { t: "Personalisation & Offers", b: "Right-time, right-channel offers on top of card-level event streams. Used by every top-10 issuer; differentiated by data freshness and content ops." },
    { t: "Customer Lifetime Value",   b: "CLV uplift models for portfolio actions — line increases, retention saves, upgrades. Bank-grade calibration is the moat." },
    { t: "Next-Best-Action / RM Copilots", b: "GenAI summarisation of customer history into agent prompts. Tredence has BFSI-tested copilots, including KYC/KYB document insights." },
    { t: "Churn & Attrition",         b: "Real-time risk-of-attrition signals fused with proactive retention offers. Lift typically 12–25% on win-back lists." },
  ];

  const qx = 0.5, qy = 1.95, qw = 6.2, qh = 2.4;
  const positions = [
    { x: qx,             y: qy },
    { x: qx + qw + 0.15, y: qy },
    { x: qx,             y: qy + qh + 0.15 },
    { x: qx + qw + 0.15, y: qy + qh + 0.15 },
  ];
  cxItems.forEach((it, i) => {
    const p = positions[i];
    s.addShape("rect", { x: p.x, y: p.y, w: qw, h: qh, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    s.addShape("rect", { x: p.x, y: p.y, w: 0.1, h: qh, fill: { color: i % 2 === 0 ? C.navy : C.gold }, line: { type: "none" } });
    s.addText(it.t, {
      x: p.x + 0.3, y: p.y + 0.15, w: qw - 0.4, h: 0.5,
      fontFace: "Calibri", fontSize: 16, bold: true, color: C.navy, valign: "middle",
    });
    s.addText(it.b, {
      x: p.x + 0.3, y: p.y + 0.75, w: qw - 0.4, h: qh - 0.85,
      fontFace: "Calibri", fontSize: 12, color: C.ink, valign: "top",
    });
  });

  s.addText("Sources: Visa FY2025 Investor Day; Mastercard Q3 FY2025 disclosures (Services growth +25%); Tredence GenAI BFSI capability deck.", {
    x: 0.5, y: 6.85, w: 12.3, h: 0.25, ...O(T.bodySm), fontSize: 9,
  });
}

// =================================================================
// SLIDE 10 — AI FOR OPS & COMPLIANCE
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "AI USE CASES  /  OPERATIONS & COMPLIANCE",
    title: "Ops & compliance is where agentic AI proves out — disputes, AML, reconciliation",
    insight: "These are the workflows where AI's productivity gain shows up directly on the cost-to-serve line — and where buyers will sign the next 24 months of contracts.",
    page: 10,
  });

  // left chart: indicative productivity uplift
  s.addChart(pres.charts.BAR, [
    {
      name: "Productivity uplift with AI (range)",
      labels: ["Disputes & chargebacks", "AML / sanctions triage", "Reconciliation breaks", "Merchant onboarding KYB", "Issuer ops case mgmt"],
      values: [55, 45, 60, 50, 40],
    },
  ], {
    x: 0.5, y: 1.95, w: 6.4, h: 4.6, barDir: "bar",
    chartColors: [C.gold],
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    plotArea: { fill: { color: C.white } },
    catAxisLabelFontSize: 10, catAxisLabelColor: C.grey, catAxisLabelFontFace: "Calibri",
    valAxisLabelFontSize: 10, valAxisLabelColor: C.grey, valAxisLabelFontFace: "Calibri",
    valGridLine: { color: C.divider, style: "solid", size: 0.5 },
    catGridLine: { style: "none" },
    showTitle: true, title: "Illustrative productivity uplift (%) — Tredence BFSI engagements", titleFontFace: "Calibri", titleFontSize: 11, titleColor: C.navy,
    showLegend: false,
    showValue: true, dataLabelFontSize: 10, dataLabelColor: C.navy, dataLabelFontFace: "Calibri",
    dataLabelFormatCode: "0\"%\"",
    barGapWidthPct: 60,
    valAxisMinVal: 0, valAxisMaxVal: 80,
  });

  // right: agentic AI panel
  panel(s, 7.1, 1.95, 5.85, 2.2, "Why agentic AI now", [
    "Tools, memory, planners now mature enough for regulated workflows",
    "Tredence ships pre-built agents for BFSI investigations & compliance",
    "Networks (MC Agent Pay, Visa Trusted Agent Protocol) bless the pattern",
    "Audit-trail and policy-engine layers make this enterprise-safe",
  ], { accent: C.gold });

  panel(s, 7.1, 4.3, 5.85, 2.25, "Top deployments to pursue", [
    "Disputes case-handler agent → chargeback narrative + evidence ⤳ rep one-click",
    "AML alert triage → reduce false-positive load by 30–50%, free L1 capacity",
    "Reconciliation breaks → root-cause + posting recommendation",
    "KYB / merchant onboarding → document extraction + identity correlation",
  ], { accent: C.navy });

  s.addText("Source: Tredence BFSI agentic-AI deployment library; named lighthouse engagements anonymised.", {
    x: 0.5, y: 6.85, w: 12.3, h: 0.25, ...O(T.bodySm), fontSize: 9,
  });
}

// =================================================================
// SLIDE 11 — ENGINEERING: DATA INFRA
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "ENGINEERING  /  DATA INFRASTRUCTURE",
    title: "AI value collapses without the substrate — and the substrate is exactly what we sell",
    insight: "Every named AI win at Visa, Mastercard, Fiserv runs on data engineering that took 18–36 months to build. That is Tredence's largest steady-state revenue lane.",
    page: 11,
  });

  // layered architecture diagram (5 layers)
  const layers = [
    { name: "PRESENTATION", desc: "Dashboards • RM copilots • Merchant portals • Agent UIs",                 col: C.navy },
    { name: "AI / ML",       desc: "Feature stores • model serving • MLOps • model risk",                     col: C.gold },
    { name: "DATA LAKEHOUSE",desc: "Databricks Delta • Snowflake • Iceberg • governance",                     col: C.navy },
    { name: "STREAMING",     desc: "Kafka • Flink • CDC pipelines • event hubs",                              col: C.navy },
    { name: "SOURCES",       desc: "Core banking • cards • settlement • ACH • RTP • merchants • third-party", col: C.navy },
  ];
  const lY = 1.95, lH = 0.78, lGap = 0.06, lW = 7.0;
  layers.forEach((layer, i) => {
    const y = lY + i * (lH + lGap);
    s.addShape("rect", { x: 0.5, y, w: lW, h: lH, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    s.addShape("rect", { x: 0.5, y, w: 1.8, h: lH, fill: { color: layer.col }, line: { type: "none" } });
    s.addText(layer.name, { x: 0.5, y, w: 1.8, h: lH, fontFace: "Calibri", fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle" });
    s.addText(layer.desc, { x: 2.4, y, w: lW - 1.95, h: lH, fontFace: "Calibri", fontSize: 11, color: C.ink, valign: "middle" });
  });

  // right side: vendor adoption
  panel(s, 7.7, 1.95, 5.2, 4.25, "Confirmed vendor stack at target accounts", [
    "Visa  —  Databricks + Snowflake (analytics); VisaNet proprietary on Hadoop legacy; AWS for Pismo cloud-native",
    "Mastercard  —  Databricks confirmed (80% query-time / 70% storage reduction with Delta Lake); 2,000+ data scientists",
    "Fiserv  —  AWS primary for Clover/Finxact/Commerce Hub; Hadoop + Snowflake + Databricks mix on legacy financial cores",
    "All three have public Microsoft / Azure AI agreements that affect deal architecture and procurement",
  ], { accent: C.navy });

  s.addText("Tredence is a Databricks Elite partner — directly addressable in all three names.", {
    x: 0.5, y: 6.75, w: 12.4, h: 0.35,
    fontFace: "Calibri", fontSize: 12, bold: true, italic: true, color: C.gold,
  });
}

// =================================================================
// SLIDE 12 — ENGINEERING: API MODERNISATION
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "ENGINEERING  /  PLATFORMS & APIs",
    title: "Mainframe-to-cloud is no longer optional — and the API surface is the new product",
    insight: "Issuer processing, core banking, and merchant integration are all being re-platformed in parallel. Each programme is multi-year, multi-vendor, and AI-adjacent.",
    page: 12,
  });

  const mods = [
    {
      title: "Cloud-native issuer processing",
      body: "Visa Pismo ($1B, Jan 2024) and Fiserv Finxact set the template. Issuers need parallel programmes to migrate sub-ledgers off COBOL into Java/Kotlin microservices on AWS or Azure.",
      tag: "ENGAGEMENT TYPE: Multi-year platform programme",
    },
    {
      title: "API & SDK platforms for merchants & ISVs",
      body: "Fiserv Commerce Hub, Visa Direct, Mastercard Send all expose orchestration APIs. Documentation, SDKs, sandboxes, and developer experience are now product surfaces with their own roadmaps.",
      tag: "ENGAGEMENT TYPE: Platform engineering + DevX",
    },
    {
      title: "Tokenisation & key management at scale",
      body: "Visa 11.5B tokens in market; Mastercard 40% of transactions tokenised. Lifecycle, rotation, and cross-network interop are the next-quarter engineering load.",
      tag: "ENGAGEMENT TYPE: Security engineering, often blended with cloud",
    },
    {
      title: "Observability & SRE for payment rails",
      body: "Real-time rails (RTP, FedNow) have zero tolerance for latency tail. SLO programmes, chaos engineering, and synthetic transactions become required artefacts.",
      tag: "ENGAGEMENT TYPE: SRE & platform reliability",
    },
  ];

  const px = 0.5, py = 1.95, pw = 6.2, ph = 2.4;
  const ppos = [
    { x: px,             y: py },
    { x: px + pw + 0.15, y: py },
    { x: px,             y: py + ph + 0.15 },
    { x: px + pw + 0.15, y: py + ph + 0.15 },
  ];
  mods.forEach((m, i) => {
    const p = ppos[i];
    s.addShape("rect", { x: p.x, y: p.y, w: pw, h: ph, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    s.addShape("rect", { x: p.x, y: p.y, w: pw, h: 0.06, fill: { color: i === 0 || i === 3 ? C.navy : C.gold }, line: { type: "none" } });
    s.addText(m.title, {
      x: p.x + 0.2, y: p.y + 0.15, w: pw - 0.4, h: 0.5,
      fontFace: "Calibri", fontSize: 15, bold: true, color: C.navy, valign: "middle",
    });
    s.addText(m.body, {
      x: p.x + 0.2, y: p.y + 0.75, w: pw - 0.4, h: 1.25,
      fontFace: "Calibri", fontSize: 11, color: C.ink, valign: "top",
    });
    s.addText(m.tag, {
      x: p.x + 0.2, y: p.y + ph - 0.4, w: pw - 0.4, h: 0.3,
      fontFace: "Calibri", fontSize: 9.5, bold: true, color: C.gold, charSpacing: 1.5,
    });
  });
}

// =================================================================
// SLIDE 13 — THE FUTURE: AGENTIC & EMBEDDED
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "WHERE IT'S GOING  /  AGENTIC & EMBEDDED",
    title: "Agents become cardholders — the industry has 18 months to re-architect",
    insight: "Both Visa and Mastercard placed agentic-commerce bets in 2025. By 2027, agent-initiated commerce moves from demos to a measurable share of authorisations.",
    page: 13,
  });

  // timeline of agentic events — 4 cards in a row, with sequential number
  const events = [
    { date: "Apr 2025",  title: "Visa Intelligent Commerce", body: "Framework for AI-mediated checkout, account opening, and recurring payment flows." },
    { date: "Oct 2025",  title: "Visa Trusted Agent Protocol", body: "Launched at Money20/20 with 10+ partners (Microsoft, Anthropic, Adyen, others)." },
    { date: "Late 2025", title: "Mastercard Agent Pay", body: "Agentic Tokens to all US cardholders by Nov 2025; global rollout early 2026 (Microsoft alliance)." },
    { date: "2026 →",   title: "Issuer + acquirer wave", body: "Each major issuer must publish an agent-commerce policy, identity model, and dispute path." },
  ];

  // 4 horizontal cards
  const eY = 2.15, eW = 3.05, eH = 2.7, eX0 = 0.5, eGap = 0.13;
  events.forEach((e, i) => {
    const x = eX0 + i * (eW + eGap);
    s.addShape("rect", { x, y: eY, w: eW, h: eH, fill: { color: C.white }, line: { color: C.divider, width: 0.5 } });
    // top date strip
    s.addShape("rect", { x, y: eY, w: eW, h: 0.5, fill: { color: i === 2 ? C.gold : C.navy }, line: { type: "none" } });
    s.addText(e.date, { x: x + 0.15, y: eY, w: eW - 0.3, h: 0.5, fontFace: "Calibri", fontSize: 11, bold: true, color: C.white, valign: "middle" });
    // sequence number circle
    s.addShape("ellipse", { x: x + eW - 0.5, y: eY + 0.6, w: 0.32, h: 0.32, fill: { color: C.iceLt }, line: { color: i === 2 ? C.gold : C.navy, width: 1 } });
    s.addText(String(i + 1), { x: x + eW - 0.5, y: eY + 0.6, w: 0.32, h: 0.32, fontFace: "Calibri", fontSize: 10, bold: true, color: C.navy, align: "center", valign: "middle" });
    // title
    s.addText(e.title, { x: x + 0.15, y: eY + 0.65, w: eW - 0.55, h: 0.8, fontFace: "Calibri", fontSize: 13.5, bold: true, color: C.navy, valign: "top" });
    // body
    s.addText(e.body, { x: x + 0.15, y: eY + 1.45, w: eW - 0.3, h: eH - 1.55, fontFace: "Calibri", fontSize: 10.5, color: C.ink, valign: "top" });
  });

  // bottom insight panels
  panel(s, 0.5, 5.05, 6.1, 2.05, "Engineering implications", [
    "Agent identity primitives — verifiable credentials, agent-attestation, scoped tokens",
    "Policy engines that translate cardholder mandate → real-time auth-time rules",
    "New dispute & chargeback flow when an agent, not a human, initiates the txn",
  ], { accent: C.navy });
  panel(s, 6.8, 5.05, 6.1, 2.05, "AI implications", [
    "Fraud models trained on human behaviour fail on agent behaviour — retrain mandatory",
    "Risk teams need policy-aware LLMs, not generic chat-models, behind every agent",
    "Explainability shifts from \"why did the model decide\" to \"why did the agent act\"",
  ], { accent: C.gold });
}

// =================================================================
// SLIDE 14 — TREDENCE FIT & POSITIONING
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "TREDENCE FIT  /  HOW WE PLAY",
    title: "Five Tredence capabilities map cleanly onto every theme in this deck",
    insight: "We don't need a payments-specific PoV invented from scratch. We need to repackage the capabilities we already deliver across BFSI, against the named programmes inside Visa, Mastercard and Fiserv.",
    page: 14,
  });

  const caps = [
    { name: "Data Engineering",   tag: "Databricks Elite", play: "Fraud feature stores; lakehouse migrations; streaming pipelines for RTP & FedNow." },
    { name: "Generative AI for BFSI", tag: "Pre-built copilots", play: "RM copilots, KYB document insights, disclosure generation, dispute-letter agents." },
    { name: "MLOps",               tag: "Model-risk-ready", play: "Lifecycle, drift, challenger-champion, SR 11-7 governance for fraud & CLV models." },
    { name: "Next-Gen AI / Agentic", tag: "Causal + agentic", play: "AML triage agents; case-handler agents; reconciliation root-cause agents." },
    { name: "Customer Experience", tag: "CX activation", play: "Personalisation, next-best-action, CLV, churn — productised, not bespoke." },
  ];

  // table-style rows
  const capY = 1.95;
  const rowH2 = 0.74;
  // header
  s.addShape("rect", { x: 0.5, y: capY, w: 12.4, h: 0.5, fill: { color: C.navy }, line: { type: "none" } });
  ["Capability", "Tag", "How it shows up in a payments engagement"].forEach((h, i) => {
    const xs = [0.7, 3.5, 5.8];
    const ws = [2.7, 2.2, 7.0];
    s.addText(h, { x: xs[i], y: capY, w: ws[i], h: 0.5, fontFace: "Calibri", fontSize: 11, bold: true, color: C.white, valign: "middle" });
  });
  caps.forEach((cap, i) => {
    const y = capY + 0.5 + i * rowH2;
    const fill = i % 2 === 0 ? C.white : C.iceLt;
    s.addShape("rect", { x: 0.5, y, w: 12.4, h: rowH2, fill: { color: fill }, line: { color: C.divider, width: 0.25 } });
    s.addText(cap.name, { x: 0.7, y, w: 2.7, h: rowH2, fontFace: "Calibri", fontSize: 12.5, bold: true, color: C.navy, valign: "middle" });
    // tag pill
    s.addShape("roundRect", { x: 3.5, y: y + rowH2 / 2 - 0.17, w: 2.0, h: 0.34, fill: { color: C.gold }, line: { type: "none" }, rectRadius: 0.17 });
    s.addText(cap.tag, { x: 3.5, y: y + rowH2 / 2 - 0.17, w: 2.0, h: 0.34, fontFace: "Calibri", fontSize: 9.5, bold: true, color: C.white, align: "center", valign: "middle" });
    s.addText(cap.play, { x: 5.8, y, w: 7.0, h: rowH2, fontFace: "Calibri", fontSize: 10.5, color: C.ink, valign: "middle" });
  });

  // account fit summary: tableY=1.95, header=0.5, 5 rows*0.74 = 3.7 → ends at 6.15. Add gap → callout 6.3
  const calloutY = capY + 0.5 + caps.length * rowH2 + 0.15;
  s.addShape("rect", { x: 0.5, y: calloutY, w: 12.4, h: 0.55, fill: { color: C.iceLt }, line: { color: C.ice, width: 1 } });
  s.addText([
    { text: "Best-fit accounts: ", options: { fontFace: "Calibri", fontSize: 11.5, bold: true, color: C.navy } },
    { text: "Mastercard (4.35 weighted) — productise Services; ", options: { fontFace: "Calibri", fontSize: 11, color: C.ink } },
    { text: "Fiserv (4.15) — ride the One Fiserv reset; ", options: { fontFace: "Calibri", fontSize: 11, color: C.ink } },
    { text: "Visa (3.75) — anchor on Pismo data & MLOps.", options: { fontFace: "Calibri", fontSize: 11, color: C.ink } },
  ], { x: 0.7, y: calloutY + 0.02, w: 12.0, h: 0.5, valign: "middle" });
}

// =================================================================
// SLIDE 15 — APPENDIX / SOURCES
// =================================================================
{
  const s = pres.addSlide();
  chrome(s, {
    eyebrow: "APPENDIX",
    title: "Sources, glossary, and what's intentionally out of scope",
    page: 15,
  });

  // 3 columns: Sources / Glossary / Out of scope
  panel(s, 0.5, 1.95, 4.1, 5.0, "Primary sources", [
    "Visa Inc. Form 10-K FY2025 (year ended Sep 30 2025) and subsequent 10-Qs",
    "Mastercard Inc. Form 10-Q for Q3 FY2025 and Investor presentations 2024–25",
    "Fiserv Inc. Form 10-K FY2024 and Q3 FY2025 earnings materials",
    "Federal Reserve Payments Study 2025",
    "Nacha 2024 ACH Volume and Value Statistics",
    "The Clearing House RTP statistics 2024–25",
    "CFPB Final Rule §1033 (Oct 2024) and ANPR (Aug 2025)",
    "Nilson Report 2024–25 (card volume & fraud loss data)",
    "Mordor Intelligence US Payments Software Market 2025",
    "Earnings calls and 8-K filings, Visa / Mastercard / Fiserv, Jan–Nov 2025",
  ], { accent: C.navy });

  panel(s, 4.75, 1.95, 4.05, 5.0, "Glossary", [
    "ACH — Automated Clearing House (batch credit/debit rail)",
    "RTP — Real-Time Payments (TCH operated)",
    "FedNow — Federal Reserve real-time service",
    "MDR — Merchant Discount Rate",
    "BNPL — Buy Now, Pay Later",
    "KYC / KYB — Know Your Customer / Business",
    "AML — Anti-Money Laundering",
    "PCI-DSS — Payment Card Industry Data Security Standard",
    "Tokenisation — Replacing PAN with non-sensitive token",
    "Interchange — Issuer fee on card transactions",
    "PSP — Payment Service Provider",
    "Acquirer — Merchant's bank/processor",
    "Issuer — Cardholder's bank",
  ], { accent: C.gold });

  panel(s, 8.95, 1.95, 3.95, 5.0, "Intentionally out of scope", [
    "Detailed crypto / stablecoin programmes (covered separately)",
    "International schemes outside the US (UPI, PIX, EU SCT-Inst)",
    "Closed-loop retail networks (e.g., Starbucks, gift cards)",
    "Government-issued credentials & CBDC research",
    "Specific commercial terms, pricing, or contract structures",
    "Account-specific deal economics — see individual account dockets",
  ], { accent: C.navy });
}

// =================================================================
// SAVE
// =================================================================
if (!require("fs").existsSync("outputs")) require("fs").mkdirSync("outputs", { recursive: true });
pres.writeFile({ fileName: "outputs/03_US_Payments_AI_Engineering_Deck.pptx" })
  .then(fn => console.log("Wrote:", fn))
  .catch(err => { console.error(err); process.exit(1); });

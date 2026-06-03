/*
 * Tredence — Account Docket v2 Builder
 *
 * Produces three expanded dockets (Visa, Mastercard, Fiserv) from a
 * single parametrized template. Each docket is structured as 10 sections
 * with substantially more depth than v1:
 *
 *   1. Executive snapshot — headline numbers + fit tag + bottom line
 *   2. Detailed quarterly performance — 12-14 quarter table with
 *      operational drivers (volumes, segment splits, etc.) and event annotations
 *   3. Operations-driven forecast — embeds the v2 model chart with commentary
 *      on what's driving FY26-27, scenario bands, and sensitivity
 *   4. Business overview — segments, leadership bios (8+ named individuals
 *      with tenure / background), workforce, footprint
 *   5. Financial profile — margins, capital returns, balance-sheet posture
 *   6. Strategy & strategic moves — chronological 2023-2026 with implications
 *   7. Tech & data stack — every named component with cloud / data path
 *   8. AI deployment deep-dive — 4-5 named platforms per company with
 *      purpose, engineering substrate, key metrics, and Tredence opportunity
 *   9. Competitive position — direct + adjacent competitors with implications
 *  10. Risks, regulatory & ESG — disclosed risks from 10-K filings
 *  11. Tredence opportunity — pursuit roadmap with quarterly milestones
 *  12. Sources
 */

const docx = require("docx");
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  Header, Footer, PageNumber, BorderStyle, ShadingType,
  Table, TableRow, TableCell, WidthType, TableLayoutType,
  PageOrientation, ImageRun,
} = docx;

const DATA = require("./docket_v2_data.js");

const FONT = "Calibri";
const BASE = {
  navy: "0E2A4E", ink: "1F2937", grey: "475569", greyLt: "94A3B8",
  iceLt: "E8EFFC", white: "FFFFFF", divider: "C8CFE0", gold: "B8893A",
};

// =============================================================
// HELPER FACTORY — closure over the per-company palette
// =============================================================
function makeHelpers(P) {
  const tr = (text, opts = {}) => new TextRun({ text, font: FONT, ...opts });

  return {
    tr,
    spacer: (h = 100) => new Paragraph({ children: [tr("")], spacing: { before: h, after: 0 } }),

    h1(text) {
      return new Paragraph({
        children: [tr(text, { bold: true, size: 30, color: P.navy })],
        spacing: { before: 360, after: 120 },
        border: { bottom: { color: P.accent, size: 8, style: BorderStyle.SINGLE, space: 4 } },
      });
    },
    h2(text) {
      return new Paragraph({
        children: [tr(text, { bold: true, size: 25, color: P.navy })],
        spacing: { before: 280, after: 100 },
      });
    },
    h3(text) {
      return new Paragraph({
        children: [tr(text, { bold: true, size: 22, color: P.accent })],
        spacing: { before: 200, after: 80 },
      });
    },
    h4(text) {
      return new Paragraph({
        children: [tr(text, { bold: true, size: 20, color: P.navy })],
        spacing: { before: 140, after: 60 },
      });
    },
    body(text) {
      return new Paragraph({
        children: [tr(text, { size: 20, color: P.ink })],
        spacing: { before: 60, after: 60, line: 290 },
        alignment: AlignmentType.JUSTIFIED,
      });
    },
    bullet(text, level = 0) {
      return new Paragraph({
        children: [tr(text, { size: 20, color: P.ink })],
        spacing: { before: 40, after: 40, line: 280 },
        bullet: { level },
        indent: { left: 360 + level * 360, hanging: 200 },
      });
    },
    bulletRuns(runs, level = 0) {
      return new Paragraph({
        children: runs,
        spacing: { before: 40, after: 40, line: 280 },
        bullet: { level },
        indent: { left: 360 + level * 360, hanging: 200 },
      });
    },

    callout(blocks, fill = P.iceLt, accent = P.navy) {
      return new Table({
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, color: "auto", fill },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 4, color: accent },
            bottom: { style: BorderStyle.SINGLE, size: 4, color: accent },
            right: { style: BorderStyle.SINGLE, size: 4, color: accent },
            left: { style: BorderStyle.SINGLE, size: 18, color: accent },
          },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: blocks.map(b => new Paragraph({
            children: Array.isArray(b) ? b : [tr(b, { size: 20, color: P.ink })],
            spacing: { before: 40, after: 40, line: 280 },
          })),
        })] })],
        layout: TableLayoutType.FIXED,
        width: { size: 9360, type: WidthType.DXA },
      });
    },

    dataTable(headerCells, rows, colWidths, smallFont = false) {
      const totalW = colWidths.reduce((a, b) => a + b, 0);
      const headerRow = new TableRow({
        tableHeader: true,
        children: headerCells.map((h, i) => new TableCell({
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, color: "auto", fill: P.navy },
          margins: { top: 90, bottom: 90, left: 100, right: 100 },
          children: [new Paragraph({
            children: [tr(h, { bold: true, size: smallFont ? 14 : 17, color: P.white })],
            spacing: { before: 0, after: 0 },
          })],
        })),
      });
      const bodyRows = rows.map((row, ri) => new TableRow({
        children: row.map((cell, ci) => new TableCell({
          width: { size: colWidths[ci], type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, color: "auto", fill: ri % 2 === 0 ? P.white : P.iceLt },
          margins: { top: 70, bottom: 70, left: 100, right: 100 },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 2, color: P.divider },
            bottom: { style: BorderStyle.SINGLE, size: 2, color: P.divider },
            left: { style: BorderStyle.NONE, size: 0, color: P.divider },
            right: { style: BorderStyle.NONE, size: 0, color: P.divider },
          },
          children: [new Paragraph({
            children: [tr(String(cell), {
              size: smallFont ? 13 : 16,
              color: ci === 0 ? P.navy : P.ink,
              bold: ci === 0,
            })],
            spacing: { before: 0, after: 0, line: smallFont ? 220 : 240 },
          })],
        })),
      }));
      return new Table({
        rows: [headerRow, ...bodyRows],
        layout: TableLayoutType.FIXED,
        width: { size: totalW, type: WidthType.DXA },
      });
    },

    image(filepath, widthPx = 680, heightPx = 340) {
      return new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 60 },
        children: [new ImageRun({
          data: fs.readFileSync(filepath),
          transformation: { width: widthPx, height: heightPx },
        })],
      });
    },
    caption(text) {
      return new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [tr(text, { size: 16, italic: true, color: P.grey })],
        spacing: { before: 20, after: 120 },
      });
    },
    pageBreak: () => new Paragraph({ children: [tr("")], pageBreakBefore: true }),
  };
}

// =============================================================
// COMPANY-SPECIFIC NARRATIVE BLOCKS
// =============================================================
const NARRATIVES = {
  Visa: {
    executiveBody: "Visa Inc. is the world's largest payments network by transaction count and the company that defines what \"payments at scale\" looks like. FY25 net revenue was $40.0B (+11% YoY), the most accelerated growth rate in three years was posted in Q2 FY26 ($11.2B, +17%), and McInerney's three-engine strategy — Consumer Payments, New Flows, Value-Added Services — has now generated three consecutive quarters of double-digit growth across each. Visa is positioning itself as a \"payments hyperscaler\" — a reframe that emerged on the Q1 FY26 call and signals that AI, real-time money movement, tokenisation and stablecoins are first-party Visa concerns, not adjacencies. This docket is structured as the pursuit-readiness package for the Tredence team walking into the account.",

    quarterlyCommentary: [
      ["FY23 → FY24 (steady consolidation)", "FY24 was the year Visa locked in the McInerney-era strategy: three-engine reporting, $1B Pismo acquisition closed January 2024, and visible investment in fraud AI through preparation for the Featurespace acquisition. Net revenue grew from $32.65B to $35.93B (+10%) — steady, not spectacular. The data-processing line (most directly impacted by pricing actions and processed-transaction growth) was the most consistent driver."],
      ["FY24 → FY25 (acceleration begins)", "FY25 was the inflection. Net revenue grew to $40.0B (+11.3%), with data-processing revenue specifically growing 17% in Q4 FY25 — a 6-percentage-point acceleration from data-processing growth in FY24. This is the financial signature of AI-driven services and pricing actions starting to land. Visa Intelligent Commerce was announced April 30, 2025, and Trusted Agent Protocol launched at Money20/20 in October 2025 with 10+ partners including Anthropic, Microsoft, Adyen and Stripe. Litigation provisions spiked in Q4 FY25 driving GAAP opex +40% YoY in that quarter, but the underlying business metrics — payments volume $14T (+8% CC), processed transactions 258B (+10%), cross-border volume +13% — were all strong."],
      ["FY25 → FY26 in flight (most accelerated growth in three years)", "The two reported quarters of FY26 (Q1 +15%, Q2 +17%) extend the FY25 acceleration. Both quarters exceeded analyst expectations. Visa is now adding ~$5.4B of net revenue in 12 months — about the size of all of Fiserv's Merchant Solutions segment — and client incentives are growing 17% as Visa pays more to keep renewal deals (\"over 20% of payment volume impacted\" in Q1 FY26 per management commentary)."],
    ],

    leadBuyerStrategy: "The buying centre for Tredence is the Technology org under Rajat Taneja (Pismo integration, MLOps, fraud-AI infrastructure) or the Services & Solutions org under Antony Cahill (VAS productisation, issuer engagement). Year-1 ACV $2.5–4.0M is realistic for a multi-quarter procurement cycle; tier-1 reference value is high.",
  },

  Mastercard: {
    executiveBody: "Mastercard is the most aggressive of the three networks on services productisation, and the financial signature shows it. FY25 net revenue was $32.80B (+16.5%) — the highest growth rate of the three companies. Value-added services and solutions grew 25% in Q3 2025 and 22% in Q1 2026, materially outpacing the underlying payment-network revenue (+12% in Q4 2025). The Recorded Future acquisition ($2.65B, closed December 2024) was packaged as Mastercard Threat Intelligence and launched at Money20/20 in October 2025; Agent Pay with Microsoft and OpenAI rolled out to all US cardholders by November 2025. By the time Tredence walks into a meeting, the buyer should expect us to know all of these by name.",

    quarterlyCommentary: [
      ["FY23 → FY24 (services thesis is established)", "FY24 net revenue grew from $25.10B to $28.16B (+12.2%). The strategic narrative crystallised: payment-network revenue is the durable cash flow, but value-added services and solutions is the growth engine. Acquisitions of Recorded Future ($2.65B, announced August 2024, closed December 2024) and Minna Technologies (closed 2024, subscription management) were the largest M&A bets of the year and underwrote the services thesis explicitly."],
      ["FY24 → FY25 (productisation pays off)", "FY25 net revenue grew to $32.80B (+16.5%) — the strongest growth rate of the three companies in this package. Services revenue specifically grew 25% in Q3 2025 and 23% for the full year. Three things happened simultaneously: Recorded Future was packaged as Mastercard Threat Intelligence and launched at Money20/20 in October 2025; Agent Pay and Agentic Tokens rolled out to all US cardholders by November 2025 alongside the Microsoft/OpenAI alliance; Mastercard Commerce Media network launched in Q3 2025. Each translates services investment into recurring services revenue."],
      ["FY25 → FY26 (one-time noise but durable trajectory)", "Q1 2026 was reported at $8.40B (+16%) — a deceleration from the +17–18% trend of late 2025, but largely explained by FX headwind (16% nominal, 12% currency-neutral) and a one-time $96M Q1 restructuring charge in operating expenses. Management guided Q2 2026 to low-double-digit growth currency-neutral. The April 2026 BVNK acquisition extends the stablecoin thesis and signals that agent-payment and stablecoin-payment infrastructure are converging. Tredence's operations-driven model forecast: FY26 $38.4B (+17.0%), FY27 $43.2B (+12.6%)."],
    ],

    leadBuyerStrategy: "The buying centre for Tredence is the Services & Solutions org under Craig Vosburg — a combined product + engineering + commercial accountability that is the single most receptive buyer in the package. Secondary path is via Raj Seshadri (Data & Services president, acquired-companies integration). Year-1 ACV $2.5–4.0M; the Microsoft/OpenAI alliance is a tailwind for any vendor that can show fast integration.",
  },

  Fiserv: {
    executiveBody: "Fiserv is the largest US merchant acquirer and one of the two dominant issuer processors. FY24 revenue was $20.46B; FY25 came in at $21.19B (+3.6% as-reported, +3.8% organic) — a sharp deceleration from FY24's ~16% organic growth. The October 2025 \"One Fiserv\" action plan, launched with new CEO Mike Lyons (ex-PNC President, named May 2025), is the response. Management has guided 2026 organic revenue growth to 1–3% with EPS contraction ($8.00–8.30 vs FY25 $8.64). The result for Tredence is a procurement window that is open right now: new leadership wants diagnosed problems and pre-built artefacts, not generic pitches. Year-1 ACV ceiling is the highest of the three accounts ($3.0–5.0M).",

    quarterlyCommentary: [
      ["FY23 → FY24 (consistent growth masking pockets of weakness)", "FY24 net revenue grew from $19.09B to $20.46B (+7.1%). Organic growth was +16% — strong on the surface. Merchant Solutions (Clover, Carat, CommerceHub) grew +10%. Financial Solutions (issuer processing + bank cores) grew +4%. The Q3 2024 results included a $570M non-cash impairment that masked the underlying acceleration; the Q4 2024 organic growth print of +13% confirmed that Merchant + Clover were the engines. The Bisignano-to-SSA announcement (June 2024) flagged that leadership stability would not be a given through 2025."],
      ["FY24 → FY25 (THE inflection year)", "FY25 net revenue grew to $21.19B (+3.6% as-reported, +3.8% organic) — the inflection. Three forces compounded. First, the Bisignano transition created a 9-10 month leadership gap; he formally left mid-2024 to become US Commissioner of Social Security. Second, Financial Solutions was hit by client migrations to lower-fee cores and softer non-recurring revenue. Third, the comparable base was unusually high: Q3 2024 organic +15% was always going to be hard to lap. Q3 2025 organic came in at +1%, with Financial Solutions DECLINING 3% organic. Management reset 2025 organic guidance from +10-12% (Feb 2025) to ~10% (Jul 2025) to ~3.5-4% (Oct 2025) — a 2x downward revision over the year. The October 29 \"One Fiserv\" action plan announcement was paired with a board refresh and leadership additions in technology, Clover, and merchant product/sales."],
      ["FY25 → FY26 in flight (transition year)", "Management has guided 2026 organic revenue growth to 1-3% with adjusted EPS contraction. The Q4 2025 earnings call confirmed that H1 2026 will lap a higher mix of non-recurring revenue and that Q2 will be 'the trough in terms of the rate of decline' (CFO Paul Todd). Brazil with Caixa is tracking ahead of plan; Canada accelerates with the new TD Bank relationship (acquired October 2025); a Japanese SMCC partnership for Clover is launching late 2026. Clover added 47 banks to its referral ecosystem in Q4 and refreshed the Truist relationship across 1,900 branches. Clover FY25 revenue $3.3B (+23%) — still the growth engine."],
    ],

    leadBuyerStrategy: "The buying centre for Tredence is the Operations / Technology org under the new leaders Lyons added in Q3-Q4 2025 (CTO and Clover lead are new). Secondary via Merchant Solutions for the Clover side. Year-1 ACV $3.0–5.0M (highest ceiling in the package). The leadership reset is the single largest reason this account moves in 2026 — diagnosed problems + pre-built operational AI artefacts win.",
  },
};

// =============================================================
// BUILD ONE DOCKET
// =============================================================
function buildDocketContent(company) {
  const cfg = DATA[company];
  const narrative = NARRATIVES[company];
  const P = {
    navy: BASE.navy, ink: BASE.ink, grey: BASE.grey, greyLt: BASE.greyLt,
    iceLt: cfg.accentLt, white: BASE.white, divider: BASE.divider, gold: BASE.gold,
    accent: cfg.accent, accentLt: cfg.accentLt,
  };
  const H = makeHelpers(P);
  const c = [];

  // === COVER ===
  c.push(new Paragraph({
    children: [H.tr("ACCOUNT DOCKET  /  v2", { bold: true, size: 18, color: cfg.accent, characterSpacing: 60 })],
    spacing: { before: 1400, after: 80 },
  }));
  c.push(new Paragraph({
    children: [H.tr(cfg.title, { bold: true, size: 60, color: P.navy })],
    spacing: { before: 200, after: 0 },
  }));
  c.push(new Paragraph({
    children: [H.tr("Coverage, strategy, AI deployment and pursuit opportunity — deep edition", { italic: true, size: 24, color: P.grey })],
    spacing: { before: 100, after: 600 },
  }));
  c.push(new Paragraph({
    children: [H.tr("")],
    border: { bottom: { color: cfg.accent, size: 16, style: BorderStyle.SINGLE, space: 4 } },
    spacing: { before: 0, after: 200 },
  }));
  c.push(H.callout([cfg.headline], cfg.accentLt, cfg.accent));
  c.push(H.spacer(300));
  c.push(new Paragraph({
    children: [
      H.tr("Prepared by  ", { size: 18, color: P.grey }),
      H.tr("Tredence AI Engineering", { size: 18, color: P.navy, bold: true }),
    ],
    spacing: { before: 0, after: 40 },
  }));
  c.push(new Paragraph({
    children: [
      H.tr("Status  ", { size: 18, color: P.grey }),
      H.tr("Internal — pursuit-readiness, not a commercial deal sheet", { size: 18, color: P.navy, bold: true }),
    ],
    spacing: { before: 0, after: 40 },
  }));
  c.push(new Paragraph({
    children: [
      H.tr("Data through  ", { size: 18, color: P.grey }),
      H.tr(cfg.keyStats.lastQ, { size: 18, color: P.navy, bold: true }),
    ],
    spacing: { before: 0, after: 40 },
  }));
  c.push(H.pageBreak());

  // === 1. EXECUTIVE SNAPSHOT ===
  c.push(H.h1("1.  Executive snapshot"));
  c.push(H.body(narrative.executiveBody));

  c.push(H.h3("Headline numbers"));
  c.push(H.dataTable(
    ["Metric", "Value"],
    Object.entries(cfg.keyStats).map(([k, v]) => {
      const label = {
        fy23: "FY23 net revenue",
        fy24: "FY24 net revenue",
        fy25: "FY25 net revenue (actual)",
        fy26f: "FY26 forecast (operations-driven)",
        fy27f: "FY27 forecast (operations-driven)",
        lastQ: "Most recent quarter",
        cagr: "3-year CAGR",
        indicAcv: "Indicative Year-1 ACV for Tredence",
        fy25NetIncome: "FY25 GAAP net income",
        fy25Eps: "FY25 GAAP EPS",
        fy24Opex: "FY24 non-GAAP opex",
        opMargin: "Operating margin",
        fy25Buybacks: "FY25 share repurchases",
        fy24Buybacks: "FY24 share repurchases",
        fy25Dividends: "FY25 dividends",
        fy24Dividends: "FY24 dividends",
        employees: "Employees (most recent)",
        buybackAuth: "Buyback authorisation remaining",
        buybackAuthRemaining: "Buyback authorisation remaining",
        vasShare: "VAS share of revenue",
        datasciCount: "Data scientists",
        fy25Eps: "FY25 adjusted EPS",
        fy25Fcf: "FY25 free cash flow",
        cloverFy25: "Clover FY25 revenue",
        opMarginQ4: "Q4 / full-year op margin",
        ddaCustomers: "Core banking customers",
        merchantVolume: "Merchant volume",
      }[k] || k;
      return [label, v];
    }),
    [4200, 5160]
  ));

  c.push(H.spacer(120));
  c.push(H.callout([
    [H.tr("Fit tag: ", { size: 20, bold: true, color: P.navy }),
     H.tr(cfg.fitTag, { size: 20, color: P.ink })],
    "",
    narrative.leadBuyerStrategy,
  ], cfg.accentLt, cfg.accent));

  // === 2. QUARTERLY PERFORMANCE — DETAILED ===
  c.push(H.pageBreak());
  c.push(H.h1("2.  Quarterly performance — 12-14 quarter run with operational drivers"));
  c.push(H.body("The table below covers every reported quarter from Q1 FY2023 through the most recent. Each row includes the headline net revenue plus the operational drivers Tredence uses in the FY26-27 forecast model. Source: SEC 8-K earnings releases and 10-Q filings."));

  // Build the quarterly table — first headers
  let qHeaders;
  if (company === "Visa") {
    qHeaders = ["FQ", "Cal", "Net rev", "YoY", "Service", "Data proc", "Intl txn", "Other", "Incentives", "PV cd", "PTxn", "XB ex-EU", "Notable event"];
  } else if (company === "Mastercard") {
    qHeaders = ["Q", "Cal", "Net rev", "YoY", "Payment net", "VAS&S", "Rebates", "GDV cd", "X-border", "Switched", "Notable event"];
  } else {
    qHeaders = ["Q", "Cal", "Net rev", "YoY", "Merchant", "Financial", "Corp", "Merchant org", "Financial org", "Clover", "Notable event"];
  }

  // Use smaller font and tighter columns for the wide tables
  const colWidthSets = {
    Visa:        [600, 800, 700, 500, 600, 700, 700, 600, 700, 500, 500, 500, 1960],
    Mastercard:  [600, 800, 700, 500, 800, 700, 700, 600, 600, 600, 2750],
    Fiserv:      [600, 800, 700, 500, 700, 700, 500, 700, 700, 500, 2950],
  };

  c.push(H.dataTable(qHeaders, cfg.quarterlyOps, colWidthSets[company], true));

  c.push(H.spacer(140));
  c.push(H.h3("What the trajectory shows — quarter-by-quarter narrative"));
  for (const [heading, body] of narrative.quarterlyCommentary) {
    c.push(H.h4(heading));
    c.push(H.body(body));
  }

  // === 3. OPERATIONS-DRIVEN FORECAST ===
  c.push(H.pageBreak());
  c.push(H.h1("3.  Operations-driven forecast (FY26-27)"));
  c.push(H.body("This section is generated by Tredence's operations-driven prediction model (prediction_model_v2.py). The model decomposes each company's revenue into operational drivers (volume × yield × mix, incentives, segment splits), forecasts each driver separately against long-run growth rates calibrated from management guidance, and recomposes them into total net revenue. The chart below shows each driver as a coloured layer; the forecast region begins right of the dashed vertical line."));

  c.push(H.image(cfg.forecastChart, 680, 340));
  c.push(H.caption(`${cfg.title} — operational drivers (stacked) + net revenue ($B). Source: Tredence operations-driven model; SEC 8-K filings for actuals.`));

  c.push(H.h3("Scenario analysis"));
  c.push(H.body("The chart below shows bull / base / bear scenarios derived by perturbing the underlying YoY growth rate by ±2.5pp across all drivers. The band represents the operational uncertainty inherent in a forecast horizon of 6 quarters."));
  c.push(H.image(cfg.scenariosChart, 680, 320));
  c.push(H.caption(`${cfg.title} — net revenue scenarios ($B per quarter). Source: Tredence operations-driven model.`));

  c.push(H.h3("Sensitivity — which driver matters most for FY26"));
  c.push(H.body("The tornado chart below shocks each operational driver's long-run growth by ±2pp independently and measures the impact on FY26 net revenue. The driver with the longest bar is the one whose actual growth has the biggest single influence on the FY26 outcome — i.e. the metric Tredence should anchor scenario discussions on."));
  c.push(H.image(cfg.sensitivityChart, 680, company === "Fiserv" ? 250 : 280));
  c.push(H.caption(`${cfg.title} — FY26 sensitivity to each operational driver (±2pp shock). Source: Tredence operations-driven model.`));

  c.push(H.h3("3.4  Key forecast insights"));
  let forecastInsights;
  if (company === "Visa") {
    forecastInsights = [
      "DATA PROCESSING is the most important driver of FY26 — both because of base size and because of the 17% growth signal in Q4 FY25. A 2pp move in data-processing growth shifts FY26 net revenue by ~$0.5B.",
      "OTHER REVENUE (the VAS proxy) is the fastest-growing line at 19% long-run rate. While its base is smaller, its multiplicative compounding makes it the largest FY27 swing factor.",
      "CLIENT INCENTIVES are growing at 10% long-run — a structural drag we explicitly model. The +17% growth in Q4 FY25 incentives is a single-quarter spike; if it persists, FY26 net revenue lands at the low end of the band.",
      "International transaction revenue is FX-sensitive and the largest source of unmodeled variance. Cross-border ex-Europe ran +11% local-currency in Q4 FY25 but only +10% in dollar terms — the 1pp gap is FX, which our model treats as exogenous.",
      "The forecast ENVELOPE for Visa is narrow ($45.5B-$47.3B band on FY26) because all three forecasting methods agree on direction and magnitude. Confidence in the central forecast is HIGH.",
      "Year-over-year acceleration thesis: data processing growth at +11% LR vs current trailing +14-17% means our model is intentionally MORE CONSERVATIVE than the very recent trend. If the recent acceleration sustains, actual FY26 lands in the upper band ($47B+).",
    ];
  } else if (company === "Mastercard") {
    forecastInsights = [
      "VALUE-ADDED SERVICES & SOLUTIONS is the entire FY26 growth story — modelled at 19% long-run (management Investor Day target high-teens). It contributes ~73% of FY26 net revenue growth despite being only ~28% of FY25 base.",
      "Payment network revenue contributes most of the absolute base ($22.2B FY26 base) but only 27% of incremental growth. The mix shift is structural and a +1pp acceleration in services adds more than +1pp in payment network.",
      "The Q1 2026 print of $8.40B was modestly below trend — reflects FX headwind (16% nominal vs 12% currency-neutral) and the one-time $96M restructuring charge. Our model treats this as a one-quarter event and reverts to trend in Q2 2026.",
      "Rebates are reported as informational (not subtracted from MC's net-revenue disclosure); we forecast them at 13% LR to show the gross-of-rebates picture for analysis purposes.",
      "The forecast envelope is MODERATE — the YoY-growth method reads the 17-18% late-2025 quarters as the new normal; the OLS method is more conservative. The honest planning case is the ensemble mid-point of $38.4B FY26.",
      "FY27 forecast of $43.2B implies 12.6% growth — softening from FY26's 17%. This reflects damped reversion to the high-teens long-run rate rather than the elevated late-2025 print.",
    ];
  } else {
    forecastInsights = [
      "MERCHANT SOLUTIONS (Clover, Carat, CommerceHub) is the planning anchor at 5.5% long-run growth — matches management's 2026 guidance of mid-single-digit organic for the segment.",
      "FINANCIAL SOLUTIONS is the bigger uncertainty — modelled at 2% long-run reflecting the -3% Q3 2025 and -2% Q4 2025 actual prints. If recovery is faster than guidance, FY26 lands at the high end ($22.5B).",
      "Q3 2025 was the inflection — organic growth -3% on Financial Solutions triggered One Fiserv reset. Our model treats Q3 + Q4 2025 as a regime change, with damped recovery into FY26.",
      "Clover is +23% in FY25 ($3.3B revenue) — still the growth engine inside Merchant Solutions. If Clover decelerates further (Q4 was +12% vs Q3 +14%), Merchant Solutions growth falls below 5.5% and FY26 lands at the low end.",
      "The forecast envelope is the WIDEST of the three companies because the company is in active transition. Treat FY26 as a planning range of $21.5-22.5B, not a point estimate.",
      "FY27 forecast of $22.9B (+4.3%) implies gradual recovery — if the One Fiserv operational changes pay off, FY27 could reaccelerate to 5-7% (closer to FY28 trajectory). The variable to watch is Q2 2026 organic growth.",
    ];
  }
  forecastInsights.forEach(insight => c.push(H.bullet(insight)));

  // === 4. BUSINESS OVERVIEW ===
  c.push(H.h1("4.  Business overview and organisation"));

  c.push(H.h2("4.1  Reporting structure"));
  if (company === "Visa") {
    c.push(H.body("Since FY24, Visa has reported its strategy through three formally disclosed growth engines: Consumer Payments, New Flows, and Value-Added Services. Each maps to a different buying centre with different procurement timelines."));
    c.push(H.dataTable(
      ["Engine", "What it covers", "Buying centre", "AI surface"],
      [
        ["Consumer Payments", "Card-issuing economics, interchange, settlement, tokenisation", "Chief Product & Strategy Officer (Forestell)", "Tokenisation lifecycle, agentic-commerce primitives"],
        ["New Flows", "B2B, push payments, real-time, cross-border (Visa Direct, B2B Connect)", "Head of New Flows (within Forestell's org)", "Smart routing, real-time AML, payment intelligence"],
        ["Value-Added Services", "Issuer solutions, acceptance, advisory, risk + identity ($3.2B Q1 FY26 +33%)", "Chief Services Officer (Cahill)", "Fraud (VAA, Featurespace), authentication, advisory"],
      ],
      [1700, 3200, 2300, 2160]
    ));
  } else if (company === "Mastercard") {
    c.push(H.body("Mastercard reports through three pillars. The Services & Solutions org is the single most concentrated buying centre — combining product, engineering and commercial accountability under one accountable executive."));
    c.push(H.dataTable(
      ["Pillar", "What it covers", "Buying centre", "AI surface"],
      [
        ["Consumer Payments", "Credit, debit, prepaid card economics; interchange; tokenisation", "President Consumer Payments", "DI Pro, tokenisation lifecycle"],
        ["Commercial & New Flows", "B2B, A2A, virtual cards, real-time, cross-border", "President Commercial & New Payment Flows", "Smart routing, B2B AI, real-time AML"],
        ["Services & Solutions", "VAS: fraud, identity, analytics, advisory (~24% of revenue, +25% growth)", "President Services & Solutions (Vosburg)", "Threat Intel, Brighterion, Ekata, Test & Learn, Agent Pay"],
      ],
      [1800, 3200, 2100, 2260]
    ));
  } else {
    c.push(H.body("Fiserv reports through two operating segments after the FY24 reorganisation. The October 2025 One Fiserv plan emphasises tighter integration between the segments."));
    c.push(H.dataTable(
      ["Segment", "What it covers", "FY25 weight", "Anchor products"],
      [
        ["Merchant Solutions", "POS, e-commerce, ISV, marketplaces, payment processing for merchants", "~58% of revenue", "Clover ($3.3B FY25 +23%), Carat, CommerceHub"],
        ["Financial Solutions", "Issuer processing, core banking, debit networks, output solutions", "~42% of revenue", "Finxact, DNA, Premier, Signature, CardHub/Optis, STAR/Accel"],
      ],
      [2000, 4000, 1700, 1660]
    ));
  }

  c.push(H.spacer(140));
  c.push(H.h2("4.2  Leadership and named buying centres"));
  c.push(H.body("The named individuals below are the publicly disclosed leadership team plus the buying centres Tredence should prioritise for introductions. Tenure / background noted where public."));
  c.push(H.dataTable(
    ["Name", "Role", "Background and Tredence relevance"],
    cfg.leadership,
    [2200, 2400, 4760]
  ));

  // === 5. FINANCIAL PROFILE ===
  c.push(H.h1("5.  Financial profile"));

  c.push(H.h2("5.1  Margin and capital returns"));
  c.push(H.body(`Operating margin tells the through-cycle story. ${
    company === "Visa"
      ? "Visa runs ~66-68% GAAP operating margin — the highest in the package. The FY25 jump in opex (+11% non-GAAP, +13% GAAP including litigation provision) reflects active investment in product and Featurespace integration; the margin pressure is real but absorbable given the underlying revenue acceleration. Visa returned $22.8B to shareholders in FY25 — $18.2B in buybacks (54M shares at avg $335.44) and ~$4.6B in dividends. The board authorised an additional $30B buyback in April 2025; $24.9B remains as of Sep 30 2025."
      : company === "Mastercard"
        ? "Mastercard runs ~57-58% GAAP operating margin — strong but slightly below Visa's. Q3 2025 operating margin was 58.0% (+0.6pp YoY) reflecting both acquired-company opex and underlying productivity. Mastercard repurchased $11.0B (23M shares) in 2024 and $3.6B in Q4 2025 alone. $14.5B remains authorised as of January 27 2026. The Q1 2026 restructuring charge of $96M is a one-time headwind but management framed it as 'expenses related to One Fiserv are largely baked in' — i.e. not a recurring drag."
        : "Fiserv's margin profile is materially different — it's a services and processing business, not a pure network. FY25 adjusted operating margin was 37.4% (-200bps YoY); Q4 2025 was 34.9%. The margin compression is the visible signature of the transition: investing in the franchise while revenue growth slows. FY25 adjusted EPS came in at $8.64 (above guidance); 2026 guide is $8.00-8.30 (a 3-8% decline). FY25 free cash flow was $4.44B at 93% conversion — strong despite the margin pressure."
  }`));

  c.push(H.h2("5.2  Balance sheet and capital structure"));
  if (company === "Visa") {
    c.push(H.bullet("Cash and equivalents: $13.6B as of Sep 30 2025 (down from $16.3B at the start of the year — share repurchases the primary use)."));
    c.push(H.bullet("Total equity: ~$40B; investment-grade credit; minimal financial leverage."));
    c.push(H.bullet("Litigation reserves: increased materially in Q4 FY25 reflecting the rejected interchange settlement; absolute size not disclosed but driving the GAAP opex variance."));
    c.push(H.bullet("Capital allocation priority: tech investment ($12B+ five-year commitment) + M&A (Pismo $1B, Featurespace) + buybacks ($30B newly authorised)."));
  } else if (company === "Mastercard") {
    c.push(H.bullet("Cash and equivalents: $9.3B as of Sep 30 2025."));
    c.push(H.bullet("Net debt: ~$11B; investment-grade; balance sheet flexibility for further M&A."));
    c.push(H.bullet("Litigation provisions: $96M added in Q2 2025, $504M cumulative for full-year 2025 — interchange litigation continues."));
    c.push(H.bullet("Capital allocation priority: services M&A (Recorded Future $2.65B, BVNK) + share repurchases (~$11B annual run-rate) + organic R&D."));
  } else {
    c.push(H.bullet("Free cash flow $4.44B FY25 (93% conversion) — durable even through the transition."));
    c.push(H.bullet("Acquired TD Bank Canadian merchant business October 2025 — adds Canada exposure."));
    c.push(H.bullet("Investment-grade credit; modest leverage."));
    c.push(H.bullet("Capital allocation priority: One Fiserv operational investment + Project Elevate (efficiency) + M&A (TD Canada, smaller bolt-ons) + buybacks."));
    c.push(H.bullet("Q1 2025 buyback: 9.7M shares for $2.2B."));
  }

  c.push(H.h2("5.3  Workforce, talent, and ESG posture"));
  if (company === "Visa") {
    c.push(H.body("Visa employs approximately 31,600 staff globally and has been growing headcount in FY25 — the inverse of the cost-cutting posture at Fiserv. The technology org under Rajat Taneja is the largest single function and the buying centre most relevant to Tredence. Visa is a recognised employer brand and ranks consistently in the top tier of US tech-employer surveys."));
    c.push(H.bullet("Talent strategy: Visa has stated $12B+ five-year technology investment, which translates into ongoing engineering hiring rather than headcount reduction."));
    c.push(H.bullet("ESG: Visa publishes annual ESG report; carbon-neutral operations since 2020. Climate-related disclosures align with TCFD. Diversity reporting is granular by level and function."));
    c.push(H.bullet("Talent risk: tech-talent retention against FAANG/Stripe is a chronic competitive pressure. Visa partially compensates with equity and brand."));
    c.push(H.bullet("Vendor preference: Visa procurement typically prefers tier-1 vendors with multi-year track records. Tredence's references on Databricks and BFSI will matter."));
  } else if (company === "Mastercard") {
    c.push(H.body("Mastercard employs approximately 35,000 staff globally, of which approximately 2,000 are data scientists — the largest dedicated data organisation across the three networks. The Services & Solutions org is the largest single buying centre for AI/analytics and the most receptive to Tredence's GenAI BFSI library. Mastercard runs an active campus-recruiting programme and is known for engineering-driven culture."));
    c.push(H.bullet("Talent: 2,000+ data scientists employed; combined with Brighterion (acquired 2017) and Recorded Future (acquired 2024) talent integration is ongoing."));
    c.push(H.bullet("ESG: Net-zero by 2050 commitment; signatory of UN Principles for Responsible Investment. Active diversity-in-tech programmes."));
    c.push(H.bullet("Workforce mix: heavily US + Ireland + India + Singapore — Tredence's India delivery centre aligns geographically with MC's Pune operations."));
    c.push(H.bullet("Vendor preference: MC has a published preferred-supplier programme. Tredence's existing Databricks Partner relationship is a credential."));
  } else {
    c.push(H.body("Fiserv employs approximately 38,000 staff globally — the largest workforce in the package. The Q4 2025 earnings call noted employee retention is up and top-talent retention reached a multi-year high in 2025, an important signal in the One Fiserv transition period. Multiple new leaders were added in Q3-Q4 2025 in technology, Clover, and merchant product/sales, suggesting active rebuilding rather than cost-cutting."));
    c.push(H.bullet("Talent under Lyons: new CTO and Clover lead added Q3-Q4 2025; org rebuild in flight; engagement window for vendors is best with the new leaders directly."));
    c.push(H.bullet("Workforce mix: heavily US + India + Brazil; India delivery aligned with Tredence's footprint."));
    c.push(H.bullet("ESG: less mature than the networks; reporting framework being refreshed under Lyons. ESG is unlikely to drive Tredence engagement decisions."));
    c.push(H.bullet("Operational efficiency mandate: Project Elevate (announced Q4 2025) explicitly targets cost productivity via process efficiencies and tech replacing professional services. This is the Tredence value-prop alignment."));
  }

  // === 6. STRATEGY ===
  c.push(H.pageBreak());
  c.push(H.h1("6.  Strategy and chronological strategic moves"));
  c.push(H.body("Every move below is publicly disclosed. The chronological view is the right framing for understanding the trajectory and timing the Tredence pursuit."));
  c.push(H.dataTable(
    ["Date", "Move", "Strategic implication"],
    cfg.strategicMoves,
    [1400, 3500, 4460]
  ));

  // === 7. TECH STACK ===
  c.push(H.pageBreak());
  c.push(H.h1("7.  Tech and data stack"));
  c.push(H.body("Every named component below is sourced from public engineering blogs, conference presentations, earnings call commentary, or acquired-company material. Components inferred (rather than directly disclosed) are marked as such."));
  c.push(H.dataTable(
    ["Layer", "Confirmed components", "Notes"],
    cfg.techStack,
    [2200, 3800, 3360]
  ));

  c.push(H.spacer(120));
  c.push(H.h2("7.1  Engineering culture and architectural posture"));
  let techNarrative;
  if (company === "Visa") {
    techNarrative = "Visa's tech stack reflects a deliberate hybrid posture: VisaNet remains the proprietary backbone — providing the sub-100ms authorisation latency and 8,200 tx/sec peak capacity that no other US payments operator matches — while Pismo (acquired Jan 2024) is the cloud-native bet for the next generation of issuer processing. Databricks and Snowflake coexist for analytics, reflecting an active multi-cloud, multi-vendor analytics posture; Hadoop is still in production for batch but is the explicit migration target. The Featurespace ARIC behavioural-AI integration (closed 2025) is the most recent acquired-component integration, and the productisation of ARIC inside VAA is the engineering programme to watch.";
  } else if (company === "Mastercard") {
    techNarrative = "Mastercard's tech stack is structurally more committed to Databricks than Visa's — the 80% query-time reduction publicly disclosed for Delta Lake migration signals strategic, not tactical, adoption. The acquired-company integrations (Brighterion, Ekata, Recorded Future, Dynamic Yield, APT, Vocalink, Finicity) create a 'best-of-breed but integration-heavy' substrate. The Microsoft Azure alliance for Agent Pay agent runtime is the multi-cloud counterbalance — Mastercard does not run a single-cloud strategy. Tokenisation is the deepest architectural commitment: ~40% of all transactions tokenised, and the MDES stack is being extended for Agentic Tokens.";
  } else {
    techNarrative = "Fiserv's tech stack is the most heterogeneous of the three companies — the inevitable result of multi-decade M&A (First Data merger, BillMatrix, CheckFree, Finxact, etc.). Multiple cores (DNA, Premier, Signature, Cleartouch) coexist in production with their own data models. Carat, Clover, Commerce Hub and Finxact are AWS-native modern stacks. STAR/Accel debit networks add another distinct data domain. The multi-substrate analytics (Hadoop + Snowflake + Databricks running in parallel) is the largest unaddressed technical debt and the single biggest Tredence opportunity for a lakehouse-consolidation programme. The agentOS launch on AWS Bedrock (May 2026) signals AWS as the strategic AI substrate, even though Microsoft Azure powers the AI Risk Lab.";
  }
  c.push(H.body(techNarrative));

  c.push(H.h2("7.2  Open-source and partnership posture"));
  let opensourceNarrative;
  if (company === "Visa") {
    opensourceNarrative = "Visa is a moderate contributor to open-source — primarily through Pismo's open-source projects (Pismo is a long-time AWS reference customer) and Featurespace's contributions to fraud-detection libraries. Visa is a strategic partner of: AWS (primary cloud for Pismo), Microsoft (Trusted Agent Protocol partner), Anthropic (Trusted Agent Protocol partner), Databricks (analytics partner). The Tredence relevance: Tredence's Databricks Elite tier and its alignment with Anthropic's framework provide multiple natural partnership-leverage points.";
  } else if (company === "Mastercard") {
    opensourceNarrative = "Mastercard's open-source profile is shaped by its acquired companies — Brighterion's patent-protected Smart Agents technology, Recorded Future's open threat-intelligence frameworks, and Dynamic Yield's personalisation SDKs. Mastercard is a strategic partner of: Databricks (publicly disclosed Delta Lake migration, 80% query-time reduction), Microsoft (Agent Pay runtime on Azure), OpenAI (Agent Pay alliance), Nvidia (LTM foundation model infrastructure). Tredence's positioning maps cleanly to the Databricks + Azure overlap.";
  } else {
    opensourceNarrative = "Fiserv's open-source posture is the lightest of the three — reflective of the heavy legacy stack and the conservative IT culture of community/regional bank customers. The agentOS launch on AWS Bedrock with OpenAI as strategic partner is the most significant open-tooling commitment the company has made. Strategic partners: Microsoft (Azure OpenAI for AI Risk Lab and broader AI-first operating model), OpenAI (agentOS frontier-AI partner), AWS (Bedrock for agentOS, Clover/Carat substrate). Tredence's multi-cloud delivery experience matches Fiserv's reality of running Azure + AWS in parallel.";
  }
  c.push(H.body(opensourceNarrative));

  // === 8. AI DEPLOYMENT DEEP-DIVE ===
  c.push(H.pageBreak());
  c.push(H.h1("8.  AI deployment — what's in production"));
  c.push(H.body(`This section is the heart of the docket for an AI-engineering audience. We name each AI system in production at ${cfg.title.split(" ")[0]}, describe its purpose, document the engineering substrate (cloud, data layer, model technology), summarise the key metrics, and identify the specific Tredence opportunity. The pattern across the platforms is consistent: a real-time scoring or decisioning need, a behavioural-AI core, a data substrate that needs ongoing engineering, and a model-risk governance need that has not yet been fully industrialised.`));

  cfg.aiPlatforms.forEach((platform, idx) => {
    c.push(H.h2(`8.${idx + 1}  ${platform.name}`));
    c.push(H.h4("What it does"));
    c.push(H.body(platform.purpose));
    c.push(H.h4("Engineering substrate"));
    c.push(H.body(platform.substrate));
    c.push(H.h4("Key metrics"));
    platform.keyMetrics.forEach(km => c.push(H.bullet(km)));
    c.push(H.h4("Tredence opportunity"));
    c.push(H.body(platform.tredenceFit));
  });

  // === 9. COMPETITIVE POSITION ===
  c.push(H.pageBreak());
  c.push(H.h1("9.  Competitive position"));
  c.push(H.body(`${cfg.title.split(" ")[0]} competes across two distinct dimensions: traditional payments rivals (other networks, banks, processors) and adjacent AI-and-fintech players (Stripe, Adyen, PayPal, Block) who increasingly capture the value-add layers on top of the rails. Tredence should be aware of both sets in any client conversation.`));
  c.push(H.dataTable(
    ["Competitor", "Implication for the account"],
    cfg.competitive,
    [2400, 6960]
  ));

  c.push(H.spacer(140));
  c.push(H.h2("9.1  Strategic competitive context"));
  let competitiveContext;
  if (company === "Visa") {
    competitiveContext = "Visa's competitive position rests on three pillars: scale (largest US network by transaction count), trust (the 'V' on the card is a centuries-equivalent of brand value in financial services), and breadth (consumer + commercial + cross-border + value-added services). The competitive risk is not displacement — Visa is too embedded — but margin compression as services-layer competitors (Stripe especially) capture more of the value-add per transaction. Stripe's $159B February 2026 valuation is 4× Fiserv's market cap and approaches half of Visa's market cap, despite Stripe sitting on TOP of Visa rails. The implication: Visa must continue to push services growth (VAS +33% in Q1 FY26) and own the agentic-commerce layer (Trusted Agent Protocol) to defend its share of the value-add wallet.";
  } else if (company === "Mastercard") {
    competitiveContext = "Mastercard's competitive thesis is more aggressive than Visa's on services productisation. Where Visa focuses on enabling the agent's purchase, Mastercard focuses on securing and providing intelligence around it — a higher-margin, more defensible position per the Klover.ai analysis. The Recorded Future + Threat Intelligence productisation, Decision Intelligence Pro with GenAI augmentation, and the Large Tabular Model foundation all reflect this thesis: build the most defensible AI-and-intelligence stack at the payments layer. The competitive risk is twofold: (1) Stripe at $159B captures most of the AI-developer-mindshare and could productise fraud and threat-intel separately, (2) the Cap One + Discover combine creates a third US network that could pull Cap One's MC-share-of-wallet over a multi-year transition.";
  } else {
    competitiveContext = "Fiserv competes across two distinct merchant fronts (Clover vs Square / Toast; CommerceHub vs Stripe / Adyen) and on the issuer side against FIS, Jack Henry, and the modern cloud cores (Mambu, Thought Machine, 10x). The competitive risk profile is more acute than for the networks because Fiserv operates in faster-moving software-vendor markets where switching costs are lower. The agentOS launch is Fiserv's most important competitive move since the First Data merger — it positions Fiserv as the agentic-AI distribution channel into community and regional banks, a position no other vendor has staked out. If agentOS gains adoption, it locks in Fiserv's 6,000 FI customers against modern-core encroachment. If it doesn't, Fiserv's Financial Solutions segment continues to bleed share over 2026-2028.";
  }
  c.push(H.body(competitiveContext));

  c.push(H.h2("9.2  Tredence-relevant competitive intelligence"));
  c.push(H.body(`When Tredence engages, the conversation often turns to "how should we benchmark our AI investment against [competitor]?" The bullets below are pre-prepared answers calibrated for ${cfg.title.split(" ")[0]}.`));
  if (company === "Visa") {
    c.push(H.bullet("Mastercard's Large Tabular Model on Nvidia + Databricks (CDO Magazine, April 2026) sets a new foundation-model benchmark for the payments industry. If asked, Visa is more conservative — Featurespace ARIC + RAG-as-a-Service rather than a single tabular foundation model."));
    c.push(H.bullet("Stripe's AI-billing customer base (OpenAI, Anthropic, Replit, Cursor, Perplexity) shows that the AI-economy is consolidating on Stripe rails. Visa Intelligent Commerce + Trusted Agent Protocol is the strategic response."));
    c.push(H.bullet("Cap One Discover combine is a multi-year tail risk to Visa's largest-by-volume position. Discover's network is currently the smallest of the four; Cap One has the option to migrate its $610B credit-card portfolio to Discover and capture network fees."));
    c.push(H.bullet("PayPal's new board addition Joy Chik (Microsoft) signals AI-identity emphasis at PayPal. Visa should expect renewed wallet/checkout competition through 2026-27."));
  } else if (company === "Mastercard") {
    c.push(H.bullet("Visa's $40B blocked fraud in 2024 (Sam Hamilton, VentureBeat) and 85% false-positive reduction with VAAI Score is the comparable scorecard. Mastercard DI Pro's <50ms scoring and 99.9999% uptime is the technical-bar comparable."));
    c.push(H.bullet("Stripe Radar sits in the same auth-time decisioning category as DI Pro but with merchant-side focus. Mastercard's response is to keep extending DI Pro upstream (Threat Intelligence) and downstream (issuer SaaS productisation)."));
    c.push(H.bullet("Adyen's +21% CC growth in FY25 (decelerating from prior trajectories) is a leading indicator that the enterprise-acquirer market is maturing. Mastercard's Services & Solutions growth is structurally higher."));
    c.push(H.bullet("PayPal's transition to 'commerce API' under Chriss is the wallet-side competition; Joy Chik on the board signals AI emphasis. Mastercard Agent Pay is positioned to outflank both PayPal and Visa in agent-mediated commerce."));
  } else {
    c.push(H.bullet("FIS spun off Worldpay in 2024 to refocus on banking; FIS + Fiserv combined dominate US issuer processing. Stripe Issuing and Marqeta serve fintech-native issuers; Fiserv loses ground in net-new fintech wins but defends the existing 3,200 DNA-core bank base."));
    c.push(H.bullet("Global Payments + Worldpay merger ($24.25B, closing 2025) creates a ~$25B-revenue acquirer competitor with substantial scale. Direct competition for CommerceHub and Carat."));
    c.push(H.bullet("Square (Block) is the direct Clover competitor in SMB POS — smaller revenue base but faster product velocity; Cash App ecosystem creates a consumer-financial-services flywheel Clover lacks. Toast is the restaurant-specific threat — pulling Clover's restaurant share."));
    c.push(H.bullet("Modern cloud cores (Mambu, Thought Machine, 10x) compete with DNA/Premier for new-issuer wins. agentOS is Fiserv's defensive bet — if community/regional banks adopt agentOS, they're less likely to migrate cores."));
  }

  // === 10. RISKS ===
  c.push(H.pageBreak());
  c.push(H.h1("10.  Risks, regulatory and ESG exposure"));
  c.push(H.body(`Risks below are drawn from the most recent 10-K filing, 10-Q risk factors, and earnings call commentary. They are the items Tredence should be prepared to discuss when a senior client asks "what could derail your forecast" or "what are you worried about."`));
  cfg.risks.forEach(risk => c.push(H.bullet(risk)));

  c.push(H.h3("Regulatory exposure summary"));
  if (company === "Visa" || company === "Mastercard") {
    c.push(H.bullet("Interchange litigation (Visa-MC $30B settlement rejected Jun 2024) — ongoing merchant negotiation + CCCA legislative bill pending in Congress"));
    c.push(H.bullet("CFPB Section 1033 (open banking) — finalised Oct 2024, effective Jan 2025, stayed and reopened Aug 2025; long-term data portability risk"));
    c.push(H.bullet("PCI-DSS v4.0 — effective March 2025; affects all card-data flows; requires MFA and scripted page integrity controls"));
    c.push(H.bullet("Cross-border / sanctions: ongoing OFAC compliance; Russia exposure (de minimis post-2022)"));
    c.push(H.bullet("Antitrust review: Discover-Cap One merger approved 2024; Visa-MC under continued DOJ scrutiny"));
  } else {
    c.push(H.bullet("Banking client-driven: Fiserv's risk profile is largely tied to its bank customers' regulatory exposure"));
    c.push(H.bullet("CFPB Section 1033 — open banking changes affect core-banking customers (DNA, Premier); long-term competitive exposure"));
    c.push(H.bullet("PCI-DSS v4.0 — affects Clover, CommerceHub, Carat merchant processing"));
    c.push(H.bullet("Cross-border expansion: Brazil, Canada (TD), Japan (SMCC) — each adds local regulatory complexity"));
    c.push(H.bullet("FIUSD stablecoin programme: subject to evolving US stablecoin regulation (GENIUS Act in flight)"));
  }

  c.push(H.h3("How these risks affect Tredence's engagement model"));
  let riskMitigation;
  if (company === "Visa") {
    riskMitigation = "The Visa risk landscape favours vendors who position around durability rather than experimentation. Interchange litigation is a procurement-sentiment overhang — Visa's risk-and-compliance team will be cautious about untested vendors. Tredence's mitigation: lead with operational AI workstreams (Pismo data engineering, VAS productisation) that have measurable productivity ROI; position agentic and Trusted Agent Protocol work as Year-2 expansion. Section 1033 (if implemented) accelerates Pismo's strategic importance — Tredence's data engineering capability becomes more, not less, relevant. PCI-DSS v4.0 creates auditing/monitoring workstreams adjacent to fraud-AI MLOps that Tredence can scope into Year-1 SOWs.";
  } else if (company === "Mastercard") {
    riskMitigation = "Mastercard's risk landscape concentrates around two areas where Tredence can be the mitigation, not just the observer. First: acquisition-integration risk (Brighterion + Ekata + Recorded Future + Dynamic Yield + APT + BVNK) is exactly the data-engineering and MLOps unification problem Tredence solves. Second: the Q1 2026 restructuring charge creates internal volatility that Tredence's pre-built artefacts and accelerator-based delivery can navigate — Tredence delivers without requiring extensive client-side handholding. The agentic-commerce adoption risk (will issuers adopt Agent Pay?) is a Year-2 workstream where Tredence's productisation engineering directly addresses the adoption pace problem.";
  } else {
    riskMitigation = "Fiserv's risk profile is the most Tredence-friendly of the three. The H1 2026 weakness, margin compression, and Project Elevate efficiency mandate all create explicit demand for vendors that can deliver productivity quickly. The leadership transition risk (multiple new leaders Q3-Q4 2025) cuts both ways for Tredence: champion mobility is a procurement risk, but new leaders are more open to new vendor relationships than incumbent leaders. The multi-core sprawl risk is the single largest engineering opportunity in the package — a multi-year lakehouse consolidation programme that Tredence's UnityGo! accelerator and Databricks Elite tier are calibrated for. Tredence should explicitly underwrite a productivity ROI in the Y1 SOW to align with Lyons's efficiency mandate.";
  }
  c.push(H.body(riskMitigation));

  // === 11. TREDENCE OPPORTUNITY ===
  c.push(H.h1("11.  Tredence opportunity — pursuit roadmap"));

  c.push(H.h2("11.1  Recommended pursuit roadmap"));
  let roadmap;
  if (company === "Visa") {
    roadmap = [
      ["Q1 (now)",  "Walk this docket through partner; agree coverage owner", "Account partner"],
      ["Q1",         "Identify named champion in Technology org (Taneja's team) or VAS org (Cahill)", "Partner + sponsor"],
      ["Q1-Q2",      "Diagnostic engagement on Pismo integration data plumbing", "Lead delivery"],
      ["Q2",         "Convert diagnostic into Year-1 MSA + first SOW", "Sponsor + partner"],
      ["Q2-Q3",      "Expand into VAA / Featurespace MLOps programme", "Lead delivery"],
      ["Q3-Q4",      "Position for Trusted Agent Protocol rollout work", "Strategic advisory"],
      ["FY27",       "Multi-year programme positioning across Pismo + VAS + agentic", "Account partner"],
    ];
  } else if (company === "Mastercard") {
    roadmap = [
      ["Q1 (now)",  "Walk this docket through partner; agree coverage owner", "Account partner"],
      ["Q1",         "Request 30-min intro at Services & Solutions org (Vosburg)", "Partner + sponsor"],
      ["Q1-Q2",      "Diagnostic on DI Pro + Threat Intelligence MLOps", "Lead delivery"],
      ["Q2",         "Convert diagnostic into Year-1 MSA + first SOW (GenAI productisation)", "Sponsor + partner"],
      ["Q2-Q3",      "Expand into Agent Pay productisation for issuer customers", "Strategic advisory"],
      ["Q3-Q4",      "Position for Commerce Media data-engineering programme", "Lead delivery"],
      ["FY27",       "Multi-year services productisation programme positioning", "Account partner"],
    ];
  } else {
    roadmap = [
      ["Q1 (now)",  "Walk this docket through partner; agree coverage owner", "Account partner"],
      ["Q1",         "Request 30-min intro at Operations/Technology org under Lyons", "Partner + sponsor"],
      ["Q1-Q2",      "Diagnose top operational-AI workflows (disputes, AML, reconciliation, KYB)", "Lead delivery"],
      ["Q2",         "Convert diagnostic into Year-1 MSA + first SOW (operational AI programme)", "Sponsor + partner"],
      ["Q2-Q3",      "Lakehouse consolidation diagnostic — Hadoop + Snowflake + Databricks rationalisation", "Lead delivery"],
      ["Q3-Q4",      "Expand into Clover Assistant personalisation if engaged inside Merchant Solutions", "Strategic advisory"],
      ["FY27",       "Multi-year One Fiserv operational AI programme positioning", "Account partner"],
    ];
  }
  c.push(H.dataTable(["Quarter", "Action", "Owner"], roadmap, [1400, 5460, 2500]));

  c.push(H.spacer(140));
  c.push(H.h2("11.2  Indicative engagement structure"));
  let leadWorkstream;
  if (company === "Visa") {
    leadWorkstream = "Pismo integration data engineering + MLOps standardisation. Indicative Y1 ACV $2.5–4.0M. 9–12 month procurement; tier-1 reference value high. Best entry point is the Technology org under Rajat Taneja, or VAS productisation under Antony Cahill.";
  } else if (company === "Mastercard") {
    leadWorkstream = "GenAI productisation for Mastercard Services & Solutions. Indicative Y1 ACV $2.5–4.0M. The most receptive buying centre in the package; tailwind from the Microsoft/OpenAI alliance. Best entry point is Craig Vosburg's org; secondary path via Raj Seshadri (Data & Services president).";
  } else {
    leadWorkstream = "One Fiserv operational AI programme — disputes, AML, merchant onboarding, reconciliation. Indicative Y1 ACV $3.0–5.0M (highest ceiling in the package). Longest sales cycle; but the leadership reset is the single largest reason this account moves in 2026. Best entry point is the Operations/Technology org under the new leaders Lyons added in Q3-Q4 2025.";
  }
  c.push(H.callout([
    [H.tr("Year-1 lead workstream: ", { size: 20, bold: true, color: P.navy }),
     H.tr(leadWorkstream, { size: 20, color: P.ink })],
  ], cfg.accentLt, cfg.accent));

  c.push(H.spacer(140));
  c.push(H.h2("11.3  Year-2 and Year-3 expansion paths"));
  c.push(H.body(`The Year-1 workstream is the entry point. The expansion paths below are what Tredence's account team should be tracking from day one — they convert the engagement from a project into a multi-year platform relationship.`));
  let expansionTable;
  if (company === "Visa") {
    expansionTable = [
      ["Year 2 (FY27)", "Featurespace ARIC + VAA MLOps + synthetic-data programme", "$3.5-5.5M ACV; broadens from data engineering to model-risk governance"],
      ["Year 2 (FY27)", "VAS productisation + customer-data platform consolidation",  "$2.0-3.5M ACV; aligns with Cahill's services-revenue mandate"],
      ["Year 3 (FY28)", "Trusted Agent Protocol issuer-adoption programme",            "$2.5-4.5M ACV; productisation work for the partner ecosystem"],
      ["Year 3 (FY28)", "RAG-as-a-Service productisation for Visa Consulting & Analytics", "$1.5-3.0M ACV; extends Sam Hamilton's 1,000× retrieval thesis"],
    ];
  } else if (company === "Mastercard") {
    expansionTable = [
      ["Year 2 (2027)", "Agent Pay productisation programme for issuer customers",     "$3.5-5.0M ACV; broadens from MLOps to platform engineering"],
      ["Year 2 (2027)", "Large Tabular Model evaluation + downstream task fine-tuning", "$2.0-3.5M ACV; aligns with the multi-year LTM initiative"],
      ["Year 3 (2028)", "Commerce Media data-engineering programme",                    "$3.0-4.5M ACV; aligns with retail-media revenue trajectory"],
      ["Year 3 (2028)", "Threat Intelligence productisation for non-issuer customers",  "$2.0-3.5M ACV; extends RecFut commercial reach"],
    ];
  } else {
    expansionTable = [
      ["Year 2 (2027)", "Lakehouse consolidation programme (Hadoop + Snowflake + Databricks → unified)", "$3.5-6.0M ACV; multi-year programme; UnityGo! is the accelerator"],
      ["Year 2 (2027)", "agentOS marketplace third-party agent expansion",              "$2.5-4.5M ACV; ports more ATOM.AI agents to agentOS"],
      ["Year 3 (2028)", "Clover International expansion (Brazil, Japan) AI-engineering", "$2.0-4.0M ACV; aligns with Caixa/SMCC partnerships"],
      ["Year 3 (2028)", "FIUSD AML + risk-monitoring (if commercial volume materialises)", "$1.5-3.5M ACV; watch item, activated by stablecoin volume"],
    ];
  }
  c.push(H.dataTable(["Horizon", "Workstream", "Indicative scope"], expansionTable, [1500, 4000, 3860]));

  c.push(H.body(`The three-year arc takes Tredence's revenue from $${company === "Fiserv" ? "3-5M Year-1 to $10-15M cumulative through Year-3" : "2.5-4M Year-1 to $8-12M cumulative through Year-3"}. Equally important: the multi-year line-of-sight is what justifies dedicated coverage-partner attention internally and what positions Tredence as a strategic partner rather than a project vendor.`));

  // === 12. TREDENCE CAPABILITY MAPPING ===
  c.push(H.pageBreak());
  c.push(H.h1("12.  Tredence capability mapping"));
  c.push(H.body(`This section is the bridge between ${cfg.title.split(" ")[0]}'s named AI platforms (section 8) and Tredence's specific delivery capability. The mapping is per-platform: which Tredence offering applies, which accelerator from the ATOM.AI library is closest, which delivery model fits, and what the indicative project shape looks like. ATOM.AI is Tredence's accelerator ecosystem with 140+ AI/ML solutions and 12+ GenAI agents across BFSI, retail, CPG, manufacturing and healthcare — proven to cut time-to-value by 50%+ at enterprise scale.`));

  c.push(H.h2("12.1  Why Tredence is positioned for this account"));
  c.push(H.dataTable(
    ["Tredence credential", "Relevance to this account"],
    company === "Visa" ? [
      ["Databricks Elite Partner status (since May 2023)", "Visa runs Databricks + Snowflake; Tredence has Elite-tier access and 80+ joint Databricks clients"],
      ["ATOM.AI accelerator ecosystem (140+ AI/ML solutions, 12+ GenAI agents)", "Reduces Pismo integration MLOps build time by 50%+"],
      ["94% client NPS, 4x Databricks Retail/CPG Partner of the Year", "Track record of execution at enterprise scale — Visa's procurement bar"],
      ["ISG named Tredence a Leader in 2026 Databricks Ecosystem Partners report", "Independent analyst validation of Tredence's Databricks-on-AWS depth"],
      ["Forrester Leader, Customer Analytics Services", "Direct match for VAS productisation (CX activation, personalisation)"],
      ["BFSI-specific GenAI library: RM copilots, underwriter copilots, KYB document insights, dispute-letter agents", "Direct match to Visa's VAS roadmap and Trusted Agent Protocol partner ecosystem"],
      ["Agentic AI framework — production deployment patterns for goal-oriented systems", "Direct match for Visa Intelligent Commerce + Trusted Agent Protocol engineering"],
      ["Co-innovation delivery model (The Tredence Way)", "Aligns with Visa's multi-year platform investment model (Pismo, Featurespace, VAS)"],
    ] : company === "Mastercard" ? [
      ["Databricks Elite Partner — Mastercard runs Databricks (publicly disclosed 80% query-time reduction)", "Direct partner-tier alignment with Mastercard's lakehouse strategy"],
      ["ATOM.AI accelerator ecosystem (140+ AI/ML solutions, 12+ GenAI agents)", "DI Pro MLOps + Threat Intelligence pipeline build time reduced 50%+"],
      ["94% client NPS, 2025 AMER Growth Partner of the Year (Databricks)", "Demonstrated growth-stage Databricks delivery capability"],
      ["ISG Leader 2026 in Databricks Ecosystem Partners", "Independent analyst validation matters for Mastercard's vendor diligence"],
      ["Forrester Leader, Customer Analytics Services", "Direct match for Dynamic Yield + APT productisation roadmap"],
      ["BFSI-specific GenAI library: RM copilots, underwriter copilots, fraud-investigation agents, AML triage agents", "Direct fit with Services & Solutions portfolio sold to MC's issuer customers"],
      ["Agentic AI fraud-detection blueprint (published Dec 2025) — enterprise-grade architecture", "Direct match for DI Pro+RecFut integration and Agent Pay risk layer"],
      ["Synthetic-data and privacy-preserving ML capabilities", "Match for MC's Large Tabular Model PII-stripped training pipeline"],
    ] : [
      ["Databricks Elite Partner — Fiserv runs Databricks alongside Hadoop and Snowflake", "Tredence Elite-tier access fits Fiserv's multi-substrate consolidation challenge"],
      ["ATOM.AI accelerator ecosystem (140+ AI/ML solutions, 12+ GenAI agents)", "agentOS marketplace participation: Tredence-built agents alongside Arva, Cognext, Osfin.ai"],
      ["94% client NPS, Forrester Leader Customer Analytics Services", "One Fiserv operational AI workstream alignment"],
      ["Agentic AI fraud-detection blueprint (production-grade, published Dec 2025)", "Direct match for AI Risk Lab productisation and agentOS partner-agent development"],
      ["BFSI-specific GenAI library: dispute-investigation agents, AML triage, KYB document insights, reconciliation copilots", "Direct match to One Fiserv operational-efficiency mandate"],
      ["Co-innovation delivery model (The Tredence Way)", "Aligns with Lyons's commercial-relationship-deepening strategy"],
      ["Lakehouse migration & consolidation experience (Databricks Unity Catalog, UnityGo!)", "Direct fit for Hadoop + Snowflake + Databricks rationalisation"],
      ["140+ accelerators reduce time-to-value 50%+", "Critical given Fiserv's H1 2026 efficiency mandate and procurement window"],
    ],
    [4000, 5360]
  ));

  c.push(H.spacer(120));
  c.push(H.h2(`12.2  Platform-by-platform Tredence mapping`));
  c.push(H.body(`The table below maps each of ${cfg.title.split(" ")[0]}'s named AI platforms (from section 8) to a specific Tredence delivery offering and an indicative engagement shape. Engagement shapes are sized for Year-1; multi-year extensions are signposted where applicable.`));

  // Tredence platform mapping table per company
  let platformMap;
  if (company === "Visa") {
    platformMap = [
      ["VAA + VAAI Score",                 "MLOps + Model Risk Governance",    "ATOM.AI MLOps accelerator + SR 11-7 documentation framework",     "12-month, $1.2M-$1.8M Y1"],
      ["Deep Authorization + RAG",         "GenAI Productisation",              "ATOM.AI RAG accelerator + domain-embedding eval harness",         "9-month, $1.0M-$1.5M Y1"],
      ["Dispute Intelligence + Doc Analyzer","Multi-modal Document AI",         "ATOM.AI document-intelligence accelerator (12+ GenAI agents)",    "9-month, $1.0M-$1.5M Y1"],
      ["Intelligent Commerce + TAP",       "Agentic AI Engineering",            "Agentic AI fraud blueprint + agent-identity primitives",          "12-18 month, $1.5M-$2.5M Y1"],
      ["Pismo issuer processing",          "Data Engineering + MLOps",          "UnityGo! (Databricks Unity Catalog) + Brickbuilder solutions",    "12-month, $2.0M-$3.0M Y1 → LEAD WORKSTREAM"],
      ["VAS productisation",                "Customer Data Platform + CX",      "MarTech Modernization + customer data platform accelerator",       "9-12 month, $1.5M-$2.5M Y1"],
    ];
  } else if (company === "Mastercard") {
    platformMap = [
      ["Decision Intelligence Pro",        "MLOps + Synthetic Data",            "ATOM.AI MLOps + synthetic-data generation framework",              "12-month, $1.5M-$2.5M Y1 → LEAD WORKSTREAM"],
      ["Large Tabular Model foundation",   "Privacy-preserving ML Pipeline",    "Privacy-preserving training + eval harness for tabular models",    "12-18 month, $1.2M-$2.0M Y1"],
      ["MC Threat Intelligence (RecFut)",   "Graph Engineering + MLOps",          "Threat-intel enrichment pipelines + entity-resolution at scale",   "9-month, $1.0M-$1.5M Y1"],
      ["Agent Pay + Agentic Tokens",        "Agentic AI for Issuers",            "Agentic AI blueprint + policy-aware LLM integration patterns",      "12-month, $1.2M-$2.0M Y1"],
      ["Dynamic Yield + APT + Ekata",       "CX Activation + Causal Modelling",  "Customer 360 accelerator + causal-modelling templates",            "9-month, $1.0M-$1.5M Y1"],
    ];
  } else {
    platformMap = [
      ["agentOS (May 2026 launch)",         "Third-Party Agent Development",     "ATOM.AI 12+ GenAI agents — port to agentOS marketplace",          "12-month, $2.0M-$3.0M Y1 → LEAD WORKSTREAM"],
      ["Microsoft Azure OpenAI alliance",   "Azure OpenAI Operating-Model Build", "Azure-native delivery, Responsible AI framework",                  "12-month, $1.5M-$2.5M Y1"],
      ["Fiserv AI Risk Lab",                "Operational AI + Lakehouse",         "ATOM.AI operational-AI library (12+ agents) + UnityGo!",          "12-18 month, $2.0M-$3.0M Y1"],
      ["Clover Assistant",                  "Merchant Personalisation",           "Retail.Atom.ai accelerator + voice/NL interface patterns",         "9-month, $1.0M-$1.5M Y1"],
      ["FIUSD stablecoin",                  "AML / Risk Monitoring at Speed",     "Watch item; AML triage agent if volume materialises",              "Year-2 expansion"],
    ];
  }

  c.push(H.dataTable(
    ["Account platform", "Tredence offering", "Specific accelerator / framework", "Engagement shape"],
    platformMap,
    [2000, 2400, 2960, 2000]
  ));

  c.push(H.spacer(140));
  c.push(H.h2("12.3  Differentiated Tredence value-prop for this account"));
  c.push(H.body(`The qualitative differentiators below are the specific arguments the deal team should be ready to walk through. These are what separate Tredence from generic GSI competitors (Accenture, Deloitte, TCS, Infosys) in the AI-engineering buying centre.`));

  if (company === "Visa") {
    c.push(H.bullet("Pismo on AWS is a Databricks + Snowflake play — Tredence's Elite tier and 80+ joint Databricks clients is direct credential. Most GSIs are deeper in legacy data stacks."));
    c.push(H.bullet("VAS productisation is a customer-data platform problem. Tredence's MarTech accelerator and Forrester-Leader CX practice is the rare match."));
    c.push(H.bullet("Trusted Agent Protocol partners include Anthropic and Microsoft — Tredence's agentic-AI framework and BFSI-specific GenAI library is positioned to be a delivery partner without competing for the rails."));
    c.push(H.bullet("Tier-1 brand: a Visa case study is the highest-prestige BFSI logo Tredence could add. Sales-team-level priority justified."));
    c.push(H.bullet("Co-innovation model fits Visa's $12B+ five-year tech-investment cadence — multi-year programme, not one-off SOW."));
  } else if (company === "Mastercard") {
    c.push(H.bullet("Mastercard publicly disclosed 80% query-time reduction on Databricks Delta Lake — Tredence's Elite-tier Databricks status and 4x Retail/CPG Partner of the Year is direct credential."));
    c.push(H.bullet("Services & Solutions is sold to issuers — Tredence's BFSI GenAI library (RM copilots, KYB, fraud agents) maps directly to what MC needs to package and resell."));
    c.push(H.bullet("Large Tabular Model is a privacy-preserving training pipeline problem. Tredence's data engineering and synthetic-data capability is a precise match."));
    c.push(H.bullet("Tredence Agentic AI blueprint (published Dec 2025) gives the team a published POV to walk in with — credibility-builder vs generic GSIs."));
    c.push(H.bullet("Microsoft + OpenAI alliance creates a delivery tailwind: Tredence's Azure-native delivery experience plus the Databricks angle covers both sides of the stack."));
  } else {
    c.push(H.bullet("agentOS opens a third-party agent marketplace — Tredence's ATOM.AI library (140+ accelerators, 12+ GenAI agents) is portable to that marketplace alongside Arva, Cognext, Osfin.ai."));
    c.push(H.bullet("One Fiserv operational mandate is exactly Tredence's BFSI operational-AI sweet spot: disputes case-handler agents, AML triage, KYB document insights, reconciliation copilots."));
    c.push(H.bullet("Lakehouse consolidation across Hadoop + Snowflake + Databricks is a multi-year programme — Tredence's UnityGo! accelerator (50% implementation-time reduction) is the credential."));
    c.push(H.bullet("Tredence's 94% NPS is the kind of risk-mitigation reference Lyons's new leadership will demand for any Y1 vendor."));
    c.push(H.bullet("Microsoft Azure OpenAI alliance plus AWS Bedrock for agentOS — Tredence delivers across both clouds without forcing a single-cloud bias."));
  }

  // === 13. ENGAGEMENT MECHANICS ===
  c.push(H.h1("13.  Engagement mechanics — risks, mitigations, success metrics"));

  c.push(H.h2("13.1  Engagement risks to manage"));
  c.push(H.body(`Every multi-quarter engagement has predictable failure modes. The risks below are calibrated specifically to ${cfg.title.split(" ")[0]}'s buying culture, procurement patterns, and known vendor history. Mitigation is the deal team's responsibility before scaling.`));

  let engagementRisks;
  if (company === "Visa") {
    engagementRisks = [
      ["Long procurement cycles", "9-12 months from first conversation to signed MSA for tier-1 vendors", "Start with a paid diagnostic engagement ($150-300K) to compress the trust-build cycle"],
      ["Tech-org gatekeeping (Taneja)", "All engineering vendor decisions ladder up to Rajat Taneja's team", "Identify a named technical sponsor 2 levels below before pitching"],
      ["Concentrated incumbent landscape", "Accenture and Cognizant have deep Visa relationships", "Differentiate on Databricks Elite tier + ATOM.AI accelerator specificity, not generic capability claims"],
      ["Multi-year programme expectations", "Visa expects vendors to commit to multi-year roadmaps, not single SOWs", "Co-innovation model framing from the first conversation"],
      ["Pismo integration complexity", "Multi-year migration with high coordination cost", "Scope Year-1 SOW around a specific Pismo data-bridge use case, not the full integration"],
    ];
  } else if (company === "Mastercard") {
    engagementRisks = [
      ["Services & Solutions has many existing vendors", "Vosburg's org runs concurrent vendor relationships; competing for share-of-wallet", "Lead with a differentiated artefact (agentic AI blueprint) rather than generic capability"],
      ["Acquired-company integration sprawl", "Brighterion, Ekata, RecFut, Dynamic Yield, APT all have legacy delivery partners", "Position Tredence as the unifier (lakehouse + MLOps spine), not a competitor to incumbents"],
      ["Microsoft alliance bias", "MC's Agent Pay runtime is on Azure — Microsoft Consulting + Accenture have an early-mover lead", "Tredence's Databricks Elite + Azure-native delivery removes the single-cloud objection"],
      ["Litigation/reg uncertainty", "Interchange + restructuring charges affect opex budget volatility", "Frame engagement as productivity-driving (revenue-positive), not cost"],
      ["Q1 2026 restructuring period", "$96M Q1 charge signals internal reorganisation; champion may move", "Identify 2 sponsors, not 1, in case of internal shuffles"],
    ];
  } else {
    engagementRisks = [
      ["Leadership transition still in flight", "Multiple new leaders Q3-Q4 2025; cohesion unproven", "Engage at the working level (CTO direct reports) where decisions are happening day-to-day"],
      ["H1 2026 financial pressure", "Q2 will be 'trough' per CFO; opex compression mandate", "Position Y1 ACV as productivity-positive — case studies showing $220M EBITDA and $13M labor savings"],
      ["agentOS is brand-new (May 2026 launch)", "Marketplace partner slots not yet defined; partnership terms in flux", "Move fast — position as inaugural batch alongside Arva, Cognext, Osfin.ai before slot competition heats up"],
      ["Multi-core data sprawl complexity", "DNA + Premier + Signature + Cleartouch + Hadoop + Snowflake + Databricks", "Year-1 scope to ONE core's data unification, not all-or-nothing"],
      ["Procurement reform under Lyons", "New CEO likely tightening procurement; first wave matters", "Pre-built artefact + diagnosed problem + proof-of-value <60 days is the entry pattern"],
    ];
  }
  c.push(H.dataTable(
    ["Risk", "Why it bites here", "Mitigation"],
    engagementRisks,
    [2200, 3400, 3760]
  ));

  c.push(H.spacer(120));
  c.push(H.h2("13.2  Success metrics — what good looks like"));
  c.push(H.body(`These are the metrics Tredence's account team and the buying centre should agree on at the engagement-kickoff stage. Defining them upfront converts a sales relationship into a deliverable relationship.`));

  let successMetrics;
  if (company === "Visa") {
    successMetrics = [
      ["Engagement velocity", "First SOW signed within 6 months of first partner conversation"],
      ["Sponsor depth", "Two named sponsors at director-level-or-above in Technology org (Taneja's chain) or VAS org (Cahill's chain)"],
      ["Y1 revenue baseline", "$2.5-4.0M ACV from a single workstream (Pismo data engineering or VAS productisation)"],
      ["Reference value", "Visa case study (anonymised) in Tredence sales library by end of Y1 — quotable metrics from the engagement"],
      ["Multi-year line-of-sight", "Y2 expansion path identified by end of Y1 Q3 (Q3 FY2027 in Visa's fiscal)"],
      ["Delivery quality bar", "94% NPS — Tredence's standard — matched on this account"],
      ["Renewal logic", "Tredence is on the preferred-vendor list for the next two RFP cycles in scope"],
    ];
  } else if (company === "Mastercard") {
    successMetrics = [
      ["Engagement velocity", "First SOW signed within 4-5 months — MC moves faster than Visa on services vendors"],
      ["Sponsor depth", "Named champion in Services & Solutions org (Vosburg's chain) plus secondary in Data & Services (Seshadri's chain)"],
      ["Y1 revenue baseline", "$2.5-4.0M ACV — DI Pro MLOps or Threat Intelligence enrichment"],
      ["Productisation deliverable", "At least one Tredence-built capability shipped as an MC-resellable component to issuer customers"],
      ["Reference value", "Mastercard case study in Tredence library by end of Y1; high-teens services-growth tailwind alignment"],
      ["Multi-year line-of-sight", "Agent Pay productisation programme for issuers identified as Y2-Y3 expansion"],
      ["Co-innovation positioning", "Tredence cited at Mastercard internal forums (not just listed as a vendor)"],
    ];
  } else {
    successMetrics = [
      ["Engagement velocity", "First SOW signed within 3-4 months — One Fiserv urgency creates a fast lane"],
      ["agentOS marketplace participation", "Tredence accepted as an inaugural third-party agent partner alongside Arva, Cognext, Osfin.ai"],
      ["Y1 revenue baseline", "$3.0-5.0M ACV — operational AI programme (disputes + AML + KYB + reconciliation)"],
      ["Sponsor depth", "Named sponsor in CTO chain plus Co-President level acknowledgement (Suryadevara)"],
      ["Operational impact", "Quantifiable productivity gain — e.g. 30%+ analyst capacity unlock, 40%+ cycle-time reduction on disputes"],
      ["Reference value", "Fiserv case study cited in Tredence sales library; quotable from Lyons-era leadership"],
      ["Multi-year line-of-sight", "Lakehouse consolidation programme positioned as Y2; FIUSD as Y3 watch-item"],
    ];
  }
  c.push(H.dataTable(
    ["Metric", "Target / definition"],
    successMetrics,
    [3000, 6360]
  ));

  c.push(H.spacer(140));
  c.push(H.h2("13.3  Hand-off readiness — what the delivery team needs"));
  c.push(H.body(`When the engagement converts from pursuit to delivery, the delivery team needs a specific information set. The bullets below are the hand-off checklist Tredence's account partner should provide on day one.`));
  c.push(H.bullet(`This docket (v2) with the operations-driven forecast and AI deployment deep-dive`));
  c.push(H.bullet(`The relevant section of the US Payments Deep Research v2 — rails, regulation, competitive context (Stripe at $159B valuation, etc.)`));
  c.push(H.bullet(`Named sponsor + champion contacts plus org-chart context for the buying centre`));
  c.push(H.bullet(`Procurement timeline + key approval gates documented`));
  c.push(H.bullet(`Specific ATOM.AI accelerator(s) and GenAI agent(s) committed in the SOW`));
  c.push(H.bullet(`Y1 success metrics from section 13.2 above`));
  c.push(H.bullet(`Engagement risks from section 13.1 with chosen mitigations`));
  c.push(H.bullet(`Pricing rationale: which ACV band, what hours/rates breakdown, what's fixed-price vs T&M`));

  c.push(H.h2("13.4  First 90 days on the account — playbook"));
  c.push(H.body(`Day-by-day operating model for the first 90 days post-MSA-signature. The cadence below has been refined across Tredence's BFSI engagements and is calibrated for the procurement and delivery patterns of a tier-1 payments client.`));
  c.push(H.dataTable(
    ["Window", "Primary objective", "Deliverable"],
    [
      ["Days 1-14",  "Discovery sprint: stakeholder map, system inventory, data audit", "Inception memo + technical landscape document"],
      ["Days 15-30", "Use case backlog with prioritisation; quick-win identification",  "Prioritised backlog + 2 named quick-win pilots"],
      ["Days 31-60", "Quick-win pilot #1 in production; pilot #2 in build",              "Pilot #1 operational with measured baseline KPI improvement"],
      ["Days 61-75", "Pilot #2 live; Year-2 expansion case being scoped",                 "Pilot #2 live + Year-2 SOW draft"],
      ["Days 76-90", "Steering-committee review; expansion SOW negotiation",              "Y1 retrospective + Y2 SOW signed-or-in-final-review"],
    ],
    [1400, 4000, 3960]
  ));

  c.push(H.body(`The 90-day playbook converts the abstract Y1 ACV into a tangible operating rhythm. A signed Y2 SOW by day 90 is the cleanest success signal — it converts the engagement from a one-off project into a multi-year platform relationship.`));

  // === 14. SOURCES ===
  c.push(H.pageBreak());
  c.push(H.h1("14.  Sources"));
  const sources = {
    Visa: [
      "Visa Inc. Forms 8-K (earnings releases) Q1 FY2023 through Q2 FY2026 — 14 quarters via SEC EDGAR",
      "Visa Inc. Forms 10-K FY2023, FY2024, FY2025 and 10-Qs throughout FY25-FY26",
      "Visa Inc. DEF 14A (Proxy Statement) FY2025 — executive compensation, governance",
      "Visa Investor Day 2025 presentations and supplementary materials",
      "Visa newsroom: Pismo acquisition (Jun 2023 → Jan 2024), Featurespace acquisition (2024 → 2025), Visa Intelligent Commerce (Apr 2025), Trusted Agent Protocol (Oct 2025)",
      "Visa investor relations: 'Visa Announces Generative AI-Powered Fraud Solution to Combat Account Attacks' (May 2024) — VAAI Score architecture and 85% false-positive reduction claim",
      "VentureBeat (Dec 2025): 'Visa's AI edge: How RAG-as-a-service and deep learning are strengthening security and speeding up data retrieval' — Sam Hamilton, SVP Data and AI interview",
      "VentureBeat (Dec 2025): 'How VISA is using generative AI to battle account fraud attacks' — VAAI Score architecture detail",
      "Visa Corporate AI solutions page: corporate.visa.com/en/solutions/visa-protect/insights/ai-fraud-detection.html — GenAI fraud-detection framework",
      "Visa Consulting & Analytics: 'Transforming payments with generative AI technologies' — VCA insights",
      "Fintech Singapore (Apr 2026): 'Visa Rolls Out Generative AI Tools as Global Dispute Volume Rises' — 106M disputes in 2025, +35% vs 2019",
      "Visa 2025 WIPO filing on GAN-synthesised fraud training data — PatSnap patent analysis (Apr 2026)",
      "Klover.ai analysis (Jul 2025): Visa vs Mastercard agentic AI positioning",
      "Money20/20 October 2025 announcement of Trusted Agent Protocol — partner list per Visa newsroom",
      "Earnings call transcripts (Q&A) — Motley Fool, AOL Finance, The Globe and Mail, MarketScreener",
      "Nilson Report 2024-25 — card purchase volume rankings, fraud loss data",
      "Forecasts produced by Tredence prediction_model_v2.py (operations-driven); methodology in inline script comments",
      "Tredence ATOM.AI accelerator library — internal documentation: 140+ AI/ML solutions, 12+ GenAI agents",
      "Tredence Databricks Elite Partner page: tredence.com/partners/databricks — 80+ joint Databricks clients, 4x Retail & CPG Partner of the Year",
      "Tredence BFSI services page: tredence.com/industries/financial-services — RM copilots, underwriter copilots, fraud detection capabilities",
      "ISG 2026 Databricks Ecosystem Partners report — Tredence named a Leader",
      "Tredence press release (May 18, 2023): 'Tredence attains Databricks Elite Partner status' — capability credentials",
    ],
    Mastercard: [
      "Mastercard Inc. Forms 8-K (earnings releases) Q1 2023 through Q1 2026 — 13 quarters via SEC EDGAR",
      "Mastercard Inc. Forms 10-Q FY2025 and 10-K FY2024",
      "Mastercard DEF 14A (Proxy Statement) FY2025 — performance metrics, executive comp, PSU design",
      "Mastercard Investor Day 2024 — 2025-2027 long-range financial objectives (services CAGR high teens)",
      "Recorded Future acquisition press release (Aug 2024) and closing notice (Dec 2024)",
      "Mastercard newsroom: Agent Pay (Jan 2025), Threat Intelligence at Money20/20 (Oct 2025), Agentic Tokens rollout (Nov 2025), BVNK acquisition (Apr 2026)",
      "CDO Magazine (April 2026): 'Mastercard Builds AI Foundation Model to Power Payments, Security and Personalization' — Large Tabular Model technical detail, Nvidia + Databricks infrastructure",
      "CodeSmiths technical analysis (Jan 2026): 'How Mastercard Uses AI to Stop Payment Fraud in Milliseconds' — DI Pro multi-layered NN architecture, <50ms scoring, 500+ data points",
      "Brighterion / LinkedIn corporate page: 74/100 of largest US banks served, 2,000+ companies worldwide",
      "Mastercard B2B Risk Decisioning technical page: b2b.mastercard.com/ai-and-security-solutions — 99.9999% uptime, Smart Agents patent",
      "Emerj research (continuously updated): 'Artificial Intelligence at Mastercard - Current Projects and Services' — Ajay Bhalla quotes, false-decline impact",
      "PatSnap patent analysis (April 2026): 'AI fraud detection in digital payments: 70+ patents' — Brighterion 2015 US patent as field foundation",
      "Klover.ai (Jul 2025): 'Mastercard AI Strategy and Path to Dominance in Financial Intelligence' — competitive positioning vs Visa",
      "Bernard Marr analysis (Jul 2021): foundational Mastercard AI strategy with Ajay Bhalla quotes",
      "Earnings call transcripts — Motley Fool, MarketScreener, Yahoo Finance, Stock Titan, TradingView",
      "Tredence Agentic AI for Fraud Detection blueprint (Dec 2025) — published reference architecture",
      "Tredence ATOM.AI accelerator library — internal documentation: 140+ AI/ML solutions, 12+ GenAI agents",
      "Tredence Databricks Elite Partner page: tredence.com/partners/databricks",
      "Tredence GenAI services page: tredence.com/services/generative-ai — BFSI library detail",
      "ISG 2026 Databricks Ecosystem Partners report — Tredence named a Leader",
      "Forecasts produced by Tredence prediction_model_v2.py (operations-driven); methodology in inline script comments",
    ],
    Fiserv: [
      "Fiserv Inc. Forms 8-K (earnings releases) Q1 2023 through Q4 2025 — 12 quarters via SEC EDGAR",
      "Fiserv Inc. Form 10-K FY2024 and Q4 2025 supplemental schedules",
      "Fiserv Q3 2025 earnings release (October 29 2025) including the One Fiserv action plan announcement",
      "Fiserv Q4 2025 earnings call transcript via The Motley Fool, Globe and Mail, AOL Finance (February-April 2026)",
      "Fiserv press releases: TD Bank Canadian merchant acquisition (Oct 2025), Mike Lyons CEO appointment (May 2025), board refresh",
      "Fiserv investor relations (May 14, 2026): 'Fiserv Launches agentOS: The Operating System for Agentic AI in Banking' — full architecture, 6 FI partners, OpenAI + AWS",
      "Fiserv investor relations (May 14, 2026): 'Fiserv Forms Strategic Collaboration with OpenAI to Bring AI to How Fiserv Serves Financial Institutions'",
      "American Banker (May 2026): 'Fiserv has co-created AI agents with six banks and OpenAI' — Dhivya Suryadevara interview, First Interstate Bank pilot detail",
      "Windows News (Apr 2026): 'Microsoft and Fiserv Redefine Financial Services with AI Operating Model' — Azure OpenAI integration, 12K tx/sec scale",
      "PYMNTS (May 2026): 'Fiserv and OpenAI Bring Frontier AI to Banks'",
      "Stock Titan (May 2026): agentOS rollout timeline detail — beta in May, wide availability August 2026",
      "eMarketer (May 2026): 'Fiserv and OpenAI are targeting banks' biggest operational headaches'",
      "Globe Newswire (May 14 2026): 'Fiserv Launches agentOS' — primary press release with marketplace partner list",
      "Markets Media (May 2026): agentOS for agentic AI in banking — governance and bank-grade controls detail",
      "Investing.com (May 2026): Fiserv-OpenAI partnership — Dhivya Suryadevara quote on banking operational challenges",
      "Tredence Agentic AI for Fraud Detection blueprint (Dec 2025) — published reference architecture, agentOS marketplace fit",
      "Tredence ATOM.AI accelerator library — internal documentation: 140+ AI/ML solutions, 12+ GenAI agents",
      "Tredence Databricks Elite Partner page: tredence.com/partners/databricks — UnityGo! and Brickbuilder solutions detail",
      "Tredence BFSI services page: tredence.com/industries/financial-services — operational AI capabilities (disputes, AML, KYB, reconciliation)",
      "Tredence Press Release (Jun 2025): 4x Databricks Retail & CPG Partner of the Year — execution-at-scale credential",
      "ISG 2026 Databricks Ecosystem Partners report — Tredence named a Leader",
      "Forecasts produced by Tredence prediction_model_v2.py (operations-driven); methodology in inline script comments",
    ],
  }[company];
  sources.forEach(s => c.push(H.bullet(s)));

  c.push(H.spacer(200));
  c.push(new Paragraph({
    children: [
      H.tr("Prepared by Tredence AI Engineering   •   ", { size: 16, color: P.greyLt }),
      H.tr("Internal use", { size: 16, color: P.navy, bold: true }),
    ],
    alignment: AlignmentType.CENTER,
    spacing: { before: 400, after: 80 },
    border: { top: { color: cfg.accent, size: 4, style: BorderStyle.SINGLE, space: 4 } },
  }));

  return { content: c, cfg, palette: P };
}

// =============================================================
// ASSEMBLE AND WRITE
// =============================================================
async function buildOne(company) {
  const { content, cfg, palette: P } = buildDocketContent(company);

  const doc = new Document({
    creator: "Tredence AI Engineering",
    title: `${cfg.title} — Account Docket v2`,
    description: "Pursuit-readiness package",
    styles: {
      default: { document: { run: { font: FONT, size: 20, color: P.ink } } },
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
          children: [new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({
              text: `ACCOUNT DOCKET v2  /  ${cfg.title.toUpperCase()}`,
              font: FONT, size: 16, bold: true, color: P.navy, characterSpacing: 30,
            })],
            border: { bottom: { color: cfg.accent, size: 4, style: BorderStyle.SINGLE, space: 2 } },
          })],
        }),
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { top: { color: P.divider, size: 2, style: BorderStyle.SINGLE, space: 2 } },
            children: [
              new TextRun({ text: "Tredence — Internal   /   ", font: FONT, size: 16, color: P.greyLt }),
              new TextRun({ text: "Page ", font: FONT, size: 16, color: P.grey }),
              new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: P.navy, bold: true }),
              new TextRun({ text: " of ", font: FONT, size: 16, color: P.grey }),
              new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: P.navy, bold: true }),
            ],
          })],
        }),
      },
      children: content,
    }],
  });

  const buf = await Packer.toBuffer(doc);
  // Ensure outputs/ exists, write there
  const outDir = "outputs";
  if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
  const outPath = `${outDir}/${cfg.filename}`;
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath} (${(buf.length / 1024).toFixed(1)} KB)`);
}

async function main() {
  for (const company of ["Visa", "Mastercard", "Fiserv"]) {
    await buildOne(company);
  }
  console.log("All v2 dockets built.");
}
main().catch(err => { console.error(err); process.exit(1); });

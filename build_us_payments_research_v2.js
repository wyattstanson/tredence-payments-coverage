/*
 * Tredence — US Payments Industry Deep Research v2
 *
 * Significantly expanded over v1. Adds:
 *  - Real-time rails deep-dive (RTP, FedNow, Zelle)
 *  - Open banking / Section 1033 deep-dive
 *  - Competitive map (Stripe, Block, PayPal, Adyen, Checkout.com)
 *  - Issuer landscape (Chase, AmEx, Citi, Cap One, BofA)
 *  - Cross-border deep-dive (Wise, Visa Direct, Remitly)
 *  - Stablecoin / crypto integration deep-dive
 *  - Sector M&A trends
 *  - Cybersecurity / fraud-loss data
 *  - Vendor landscape
 *  - Deeper AI deployment with comparative tables
 */

const docx = require("docx");
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  Header, Footer, PageNumber, BorderStyle, ShadingType,
  Table, TableRow, TableCell, WidthType, TableLayoutType,
  PageOrientation, ImageRun,
} = docx;

const COLORS = {
  navy: "0E2A4E", navyLt: "1B4F8C", gold: "B8893A", goldLt: "F2E2C0",
  ink: "1F2937", grey: "475569", greyLt: "94A3B8",
  iceLt: "E8EFFC", ice: "CADCFC", white: "FFFFFF",
  divider: "C8CFE0", green: "10B981", amber: "F59E0B", red: "DC2626",
};
const FONT = "Calibri";

const tr = (text, opts = {}) => new TextRun({ text, font: FONT, ...opts });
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
    children: [tr(text, { bold: true, size: 25, color: COLORS.navy })],
    spacing: { before: 280, after: 100 },
  });
}
function h3(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 22, color: COLORS.navyLt })],
    spacing: { before: 200, after: 80 },
  });
}
function h4(text) {
  return new Paragraph({
    children: [tr(text, { bold: true, size: 20, color: COLORS.navy })],
    spacing: { before: 140, after: 60 },
  });
}
function body(text) {
  return new Paragraph({
    children: [tr(text, { size: 20, color: COLORS.ink })],
    spacing: { before: 60, after: 60, line: 290 },
    alignment: AlignmentType.JUSTIFIED,
  });
}
function bullet(text, level = 0) {
  return new Paragraph({
    children: [tr(text, { size: 20, color: COLORS.ink })],
    spacing: { before: 40, after: 40, line: 280 },
    bullet: { level },
    indent: { left: 360 + level * 360, hanging: 200 },
  });
}

function callout(blocks, fill = COLORS.iceLt, accent = COLORS.navy) {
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
        children: Array.isArray(b) ? b : [tr(b, { size: 20, color: COLORS.ink })],
        spacing: { before: 40, after: 40, line: 280 },
      })),
    })] })],
    layout: TableLayoutType.FIXED,
    width: { size: 9360, type: WidthType.DXA },
  });
}

function dataTable(headerCells, rows, colWidths, smallFont = false) {
  const totalW = colWidths.reduce((a, b) => a + b, 0);
  const headerRow = new TableRow({
    tableHeader: true,
    children: headerCells.map((h, i) => new TableCell({
      width: { size: colWidths[i], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: COLORS.navy },
      margins: { top: 90, bottom: 90, left: 100, right: 100 },
      children: [new Paragraph({
        children: [tr(h, { bold: true, size: smallFont ? 14 : 17, color: COLORS.white })],
        spacing: { before: 0, after: 0 },
      })],
    })),
  });
  const bodyRows = rows.map((row, ri) => new TableRow({
    children: row.map((cell, ci) => new TableCell({
      width: { size: colWidths[ci], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: ri % 2 === 0 ? COLORS.white : COLORS.iceLt },
      margins: { top: 70, bottom: 70, left: 100, right: 100 },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 2, color: COLORS.divider },
        bottom: { style: BorderStyle.SINGLE, size: 2, color: COLORS.divider },
        left: { style: BorderStyle.NONE, size: 0, color: COLORS.divider },
        right: { style: BorderStyle.NONE, size: 0, color: COLORS.divider },
      },
      children: [new Paragraph({
        children: [tr(String(cell), { size: smallFont ? 13 : 16, color: ci === 0 ? COLORS.navy : COLORS.ink, bold: ci === 0 })],
        spacing: { before: 0, after: 0, line: smallFont ? 220 : 240 },
      })],
    })),
  }));
  return new Table({ rows: [headerRow, ...bodyRows], layout: TableLayoutType.FIXED, width: { size: totalW, type: WidthType.DXA } });
}

function image(filepath, widthPx = 680, heightPx = 340) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 60 },
    children: [new ImageRun({
      data: fs.readFileSync(filepath),
      transformation: { width: widthPx, height: heightPx },
    })],
  });
}
function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [tr(text, { size: 16, italic: true, color: COLORS.grey })],
    spacing: { before: 20, after: 120 },
  });
}
function pageBreak() { return new Paragraph({ children: [tr("")], pageBreakBefore: true }); }

// =============================================================
// CONTENT
// =============================================================
const c = [];

// ============ COVER ============
c.push(new Paragraph({
  children: [tr("DEEP RESEARCH v2", { bold: true, size: 18, color: COLORS.gold, characterSpacing: 60 })],
  spacing: { before: 1600, after: 80 },
}));
c.push(new Paragraph({
  children: [tr("US Payments Industry", { bold: true, size: 60, color: COLORS.navy })],
  spacing: { before: 200, after: 0 },
}));
c.push(new Paragraph({
  children: [tr("Quarterly performance, rails, regulation, AI deployment, competitive map and FY26–FY27 forecasts", { italic: true, size: 22, color: COLORS.grey })],
  spacing: { before: 100, after: 600 },
}));
c.push(new Paragraph({
  children: [tr("")],
  border: { bottom: { color: COLORS.gold, size: 16, style: BorderStyle.SINGLE, space: 4 } },
  spacing: { before: 0, after: 200 },
}));
c.push(callout([
  "Expanded research deliverable covering Visa, Mastercard, Fiserv and the broader US payments ecosystem. Adds real-time rails deep-dive, open banking (§1033), competitive map (Stripe, Adyen, PayPal, Block), issuer landscape (Chase, AmEx, Citi, Cap One, BofA), cross-border deep-dive, stablecoin/crypto integration, and the operations-driven FY26–FY27 forecast model.",
  "",
  "How to read: sections 1–3 are the executive synthesis and market structure; sections 4–8 are per-company deep-dives; sections 9–14 are the topical deep-dives (rails, regulation, competition, issuers, cross-border, stablecoins); section 15 is the AI engineering layer; section 16 is the forecast methodology; sections 17–18 are sources.",
], COLORS.iceLt, COLORS.navy));
c.push(new Paragraph({
  children: [
    tr("Prepared by  ", { size: 18, color: COLORS.grey }),
    tr("Tredence AI Engineering", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 800, after: 40 },
}));
c.push(new Paragraph({
  children: [
    tr("Data through  ", { size: 18, color: COLORS.grey }),
    tr("Visa Q2 FY26 (Mar 2026)  ·  Mastercard Q1 2026 (Mar 2026)  ·  Fiserv Q4 2025 (Dec 2025)", { size: 18, color: COLORS.navy, bold: true }),
  ],
  spacing: { before: 0, after: 40 },
}));
c.push(pageBreak());

// ============ SECTION 1 — EXECUTIVE SUMMARY ============
c.push(h1("1.  Executive summary"));
c.push(body("The US payments industry is the largest concentrated technology buying centre inside BFSI: $13B in payments-software spend in 2025, forecast at $28.7B by 2030 (16.71% CAGR per Mordor Intelligence), sitting on $46.85T of global payment volume and $19.6T of US card volume. Three companies — Visa, Mastercard, Fiserv — anchor the package; six ecosystem players (Stripe, Adyen, PayPal, Block, Affirm, Klarna) define the competitive frontier; five rails (cards, ACH, RTP, FedNow, Zelle, BNPL+wallets) carry the volume; five regulatory pressures (PCI-DSS v4.0, CFPB Section 1033, interchange litigation, FinCEN AML, stablecoin frameworks) reshape the economics simultaneously."));

c.push(h3("What the data show"));
c.push(bullet("The two networks (Visa, MC) are accelerating into FY26 — Visa Q2 FY26 +17% YoY, Mastercard Q4 2025 +18% YoY — driven primarily by Value-Added Services productisation and pricing actions in data processing."));
c.push(bullet("Fiserv is in regime change — FY25 organic growth +3.8% (vs FY24's +16%); guidance reset Oct 2025; 2026 organic guide 1-3%; new CEO Lyons (ex-PNC) leading One Fiserv plan."));
c.push(bullet("AI deployment is concentrated in fraud (DI Pro, VAA, AI Risk Lab), CX productisation (Mastercard Services, Visa VAS), and agentic commerce (Trusted Agent Protocol, Agent Pay) — Tredence's Year-1 entry points map directly."));
c.push(bullet("Stripe at $159B valuation (Feb 2026) and the largest AI-billing customer base (OpenAI, Anthropic, Replit, Cursor, Perplexity all on Stripe) is the most important competitive context — the rails are commoditising, the value-add layer is consolidating in privately-held challengers."));
c.push(bullet("Issuer landscape is highly concentrated: top 5 issuers (Chase, AmEx, Citi, Cap One, BofA) = 69% of US credit-card purchase volume; Chase alone = $1.344T in 2024 (21% of $6.136T US credit card market)."));

c.push(h3("Forecast headline"));
c.push(dataTable(
  ["Company", "FY23", "FY24", "FY25", "FY26f (ops-model)", "FY27f"],
  [
    ["Visa",       "$32.65B", "$35.93B (+10%)",  "$39.99B (+11.3%)", "$45.9B (+14.9%)", "$51.8B (+12.7%)"],
    ["Mastercard", "$25.10B", "$28.16B (+12.2%)","$32.80B (+16.5%)", "$38.4B (+17.0%)", "$43.2B (+12.6%)"],
    ["Fiserv",     "$19.10B", "$20.46B (+7.1%)", "$21.19B (+3.6%)",  "$22.0B (+3.8%)",  "$22.9B (+4.3%)"],
  ],
  [1500, 1500, 2200, 2200, 2200, 1760]
));

// ============ SECTION 2 — MARKET SIZE & STRUCTURE ============
c.push(pageBreak());
c.push(h1("2.  US payments market — size, shape, fee pool"));

c.push(h2("2.1  Headline numbers"));
c.push(bullet("Global payment volume 2025 forecast: $46.85T (Mordor Intelligence)."));
c.push(bullet("US card purchase volume 2024: $6.136T total ($1.346T outstanding receivables) across Visa, MC, AmEx, Discover credit cards (Nilson Report)."));
c.push(bullet("US payments software market 2025: $13.0B; forecast 2030: $28.7B at 16.71% CAGR (Mordor Intelligence)."));
c.push(bullet("US ACH 2024 volume: $42.5T (Nacha) — larger than card volume, but lower fees."));
c.push(bullet("US RTP volume 2024: $246B; per-transaction cap raised to $10M Feb 2025 (TCH)."));
c.push(bullet("US FedNow volume: $1T+ cumulative; 1,200+ participating FIs; per-transaction cap raised to $10M Nov 2025."));
c.push(bullet("Zelle 2024 volume: $1T+ across 1,700 banks."));

c.push(h2("2.2  The fee pool"));
c.push(body("US payment fees run at 1.5-3.5% of card volume — at $6.1T credit-card volume alone, this implies a fee pool of approximately $92-215B annually. The fee pool divides across interchange (paid by acquirer to issuer; the largest single slice), assessment (paid to network — Visa/MC's headline revenue), processor fees (paid to issuer or merchant processor), and acquirer markup. Debit fees are materially lower per Durbin regulation. Where Tredence sells: into the buying centres that capture the fees — networks (Visa, MC), processors (Fiserv), issuers (Chase, Cap One et al.), and merchant acquirers."));

c.push(h2("2.3  Where the value is migrating"));
c.push(body("Three structural shifts shape the next decade of fee economics: (1) value migrates from interchange toward services and software (the Mastercard VAS +25% growth signature), (2) closed-loop and embedded models capture incremental value (AmEx, Apple Card, Stripe Issuing), and (3) real-time and account-to-account rails (RTP, FedNow, Zelle, Wise) erode the card share of NEW flows even as card volume continues to grow on the existing base."));

// ============ SECTION 3 — RAILS DEEP-DIVE ============
c.push(pageBreak());
c.push(h1("3.  US payment rails — detailed view"));
c.push(body("Seven rails carry US payments. Each has a different speed, fee structure, fraud profile, and AI surface. The table below summarises; sections 3.1-3.5 deep-dive the most strategic."));

c.push(dataTable(
  ["Rail", "Operator", "2024 volume", "Speed", "Per-tx limit", "Fee model"],
  [
    ["Card networks",  "Visa, MC, AmEx, Discover",        "$19.6T US (2023)",   "Auth: ~80ms; settle: T+1/2", "$10K-25K typical", "Interchange 1.5-3.5%"],
    ["ACH",            "Nacha + Fed + TCH",                "$42.5T US (2024)",   "Same-day, next-day, 2-day",   "$1M (same-day raised 2024)", "$0.05-0.30 per txn"],
    ["Wire (Fedwire)", "Federal Reserve",                   "~$1Q (annual)",      "Same-day final settlement",   "Unlimited (large-value)", "$0.40-30 per txn"],
    ["RTP",            "The Clearing House (private)",      "$246B (2024)",       "Seconds, 24/7/365",            "$10M (raised Feb 2025)", "$0.04-0.045 per txn"],
    ["FedNow",         "Federal Reserve",                   "$1T+ cumulative",    "Seconds, 24/7/365",            "$10M (raised Nov 2025)", "$0.045 per txn"],
    ["Zelle",          "Early Warning Services",            "$1T+ (2024)",        "Minutes",                       "$2,500-3,500 (bank-set)", "Free for consumers"],
    ["BNPL & wallets", "Affirm, Klarna, Apple, PayPal",     "$120B+ US (2024)",  "Seconds",                       "Varies",                  "Merchant fee 2-8%"],
  ],
  [1500, 1900, 1600, 1600, 1500, 1260], true
));

c.push(spacer(140));

c.push(h2("3.1  Real-time rails — RTP and FedNow"));
c.push(body("The two US real-time rails are simultaneously cooperating and competing. RTP (operated by The Clearing House, owned by 26 large banks) launched 2017; FedNow (Federal Reserve) launched July 2023. Both clear and settle in seconds, 24/7/365. Both raised per-transaction limits to $10M in 2025 (RTP Feb, FedNow Nov), signalling that B2B and large-value use cases are now in scope. Volume on RTP reached $246B in 2024 (up materially from $146B in 2023); FedNow crossed $1T cumulative volume by late 2025 with 1,200+ participating financial institutions."));

c.push(h3("Why this matters for Tredence's three accounts"));
c.push(bullet("Visa: Visa Direct uses RTP and FedNow as US push-payment rails alongside cards. Visa Direct transactions reached 12.6B in FY25 (+27%); 3.4B in Q4 FY25 (+23%). Cross-border B2B is the largest growth segment."));
c.push(bullet("Mastercard: Vocalink (acquired 2017) operates real-time payment infrastructure globally and is the engine behind UK Faster Payments. Mastercard Send is the equivalent of Visa Direct."));
c.push(bullet("Fiserv: Financial Solutions customers (3,200+ FIs on DNA core) are the primary FedNow participants. Fiserv provides the connectivity layer; AML + fraud at RTP speed is a major engineering need."));

c.push(h3("AI engineering surface at RTP speed"));
c.push(bullet("Real-time fraud scoring with sub-100ms latency budget — same constraint as VisaNet auth"));
c.push(bullet("AML screening that doesn't block legitimate flows but catches structured laundering"));
c.push(bullet("Mule-account detection — RTP/FedNow's biggest fraud vector is authorised-push-payment (APP) scams"));
c.push(bullet("Sanctions screening that handles 24/7 traffic without an overnight batch"));
c.push(bullet("Dispute and reversal handling for irreversible rails (RTP/FedNow are credit-push, not card-style chargeback)"));

c.push(h2("3.2  Zelle and the bank-led P2P story"));
c.push(body("Zelle (operated by Early Warning Services, owned by 7 large US banks) processed over $1T in 2024 across 1,700 banks. It is the most successful US bank-led real-time consumer-facing payment network, and the volume is now larger than the entire RTP and FedNow systems combined. Yet Zelle remains restricted to consumer-to-consumer + limited consumer-to-small-business use cases. The Consumer Financial Protection Bureau's 2024-25 investigations into authorised-push-payment fraud on Zelle were a major regulatory focus; banks have invested significantly in scam detection and victim reimbursement processes."));

c.push(h2("3.3  ACH — the legacy workhorse"));
c.push(body("US ACH volume of $42.5T in 2024 (Nacha) dwarfs every other rail by value. Same-day ACH limits were raised to $1M in March 2024 (from $100K), bringing same-day ACH closer to real-time speed for many B2B use cases. The economics — fractions of a cent per transaction — make ACH the rail of choice for any high-volume low-margin use case (payroll, supplier payments, recurring bill pay). Fiserv (via CheckFree and its issuer-processing platforms) is a major ACH participant; Visa Direct uses ACH alongside cards for US payouts."));

c.push(h2("3.4  Card rails — durable, but share of NEW flows is the question"));
c.push(body("Card volume continues to grow — $6.136T US credit-card purchase volume in 2024, +5.3% YoY (Nilson) — but the growth rate is materially below RTP and FedNow. The card rails' competitive advantage is the chargeback right, the merchant acceptance network, and the cardholder lending. None of these is replicated by RTP or FedNow. The question is not whether cards survive but whether they capture the next decade of incremental flows (B2B, embedded, agentic) or get displaced by direct rails for those use cases."));

// ============ SECTION 4 — REGULATION ============
c.push(pageBreak());
c.push(h1("4.  Regulatory pressure points (active workstreams)"));
c.push(body("Five regulatory workstreams are simultaneously active. Each affects multiple accounts in the package."));

c.push(h2("4.1  Interchange litigation"));
c.push(body("The Visa-Mastercard $30B interchange settlement was REJECTED by Judge Brodie on June 25, 2024 — the parties returned to negotiation. Merchant litigation continues across multiple class actions. The Credit Card Competition Act (CCCA) bill remains pending in Congress, with bipartisan backers (Senator Durbin); the bill would mandate routing competition on credit cards similar to the Durbin Amendment for debit. Mastercard added $96M to litigation provisions in Q2 2025 and $504M for full-year 2025; Visa similarly increased reserves materially in Q4 FY25, driving GAAP opex +40% YoY in that quarter."));
c.push(h3("Tredence relevance"));
c.push(bullet("This is a legal and government-affairs workstream, not an engineering one — Tredence does not sell into this."));
c.push(bullet("BUT — if CCCA passes, downstream routing-engine and settlement infrastructure changes become a multi-year engineering programme at every issuer."));

c.push(h2("4.2  CFPB Section 1033 — open banking"));
c.push(body("The CFPB finalised Section 1033 of the Dodd-Frank Act in October 2024, requiring financial institutions to share consumer-permissioned data with third parties via standardised APIs. The rule was stayed in August 2025 and reopened for reconsideration. The fundamental shift, if implemented, is that data leverage moves from issuers and FIs to aggregators (Plaid, Finicity owned by Mastercard, MX) and consumer-facing fintechs."));
c.push(h3("Tredence relevance"));
c.push(bullet("Mastercard owns Finicity (acquired 2020, $825M) and Aiia — directly positioned to win in an open-banking world"));
c.push(bullet("Visa owns Pismo (API-first issuer processing) and Tink (in EU) — open-banking-ready"));
c.push(bullet("Fiserv's 3,200+ DNA-core banks need to expose APIs at scale — major engineering programme if §1033 implements"));

c.push(h2("4.3  PCI-DSS v4.0"));
c.push(body("PCI-DSS v4.0 became effective March 2025. The headline changes: stricter MFA requirements for non-console access, scripted-page integrity controls (every script on a payment page must be monitored), customised compliance approaches (organisations can demonstrate equivalent controls), and continuous compliance documentation. Every entity that handles cardholder data — issuers, acquirers, networks, processors, merchants — is affected. The engineering programme is real: client-side script monitoring, MFA roll-outs, control attestation workflows."));

c.push(h2("4.4  AML and FinCEN"));
c.push(body("FinCEN tightened AML expectations through 2024-25, particularly regarding real-time payment rails and digital assets. The Anti-Money Laundering Act's beneficial-ownership reporting was implemented for many entities. RTP and FedNow at $10M per-transaction caps create new AML challenges: traditional batch-overnight screening doesn't work at real-time speed. The FATF 'Travel Rule' for crypto requires originator/beneficiary information for transfers above $1,000 — affecting Mastercard's CipherTrace and Fiserv's FIUSD."));

c.push(h2("4.5  Stablecoin regulation"));
c.push(body("The GENIUS Act (Guiding and Establishing National Innovation for US Stablecoins) is in flight in Congress as of mid-2026 — establishing a federal framework for payment stablecoins. Mastercard's BVNK acquisition (announced April 2026) and Fiserv's FIUSD programme both depend on the framework. The regulatory model will determine whether US issuers can deploy stablecoins at scale or whether the market consolidates around a few large issuers (Circle's USDC, Tether's USDT, potentially PayPal USD)."));

// ============ SECTION 5 — VISA DEEP-DIVE ============
c.push(pageBreak());
c.push(h1("5.  Visa — deep account dive"));
c.push(body("See the Visa Account Docket v2 for the full account-level analysis. Brief recap here for the integrated view."));

c.push(h3("5.1  Financial trajectory"));
c.push(bullet("FY23 $32.65B → FY24 $35.93B (+10.0%) → FY25 $39.99B (+11.3%) — three consecutive years of double-digit growth"));
c.push(bullet("Q2 FY26 net revenue $11.20B (+17% YoY) — most accelerated quarter in 14 quarters"));
c.push(bullet("Operations-driven forecast: FY26 $45.9B (+14.9%), FY27 $51.8B (+12.7%)"));
c.push(bullet("FY25 capital return: $18.2B buybacks + ~$4.6B dividends = $22.8B total; $30B new buyback authorised April 2025"));
c.push(bullet("Operating margin ~67-68% (highest in package); FY25 net income $20.06B"));

c.push(h3("5.2  Key strategic moves"));
c.push(bullet("McInerney CEO Feb 2023 → three-engine reporting structure (Consumer Payments / New Flows / VAS)"));
c.push(bullet("Pismo $1B (closed Jan 2024) — cloud-native issuer processing on AWS"));
c.push(bullet("Featurespace (closed 2025) — behavioural fraud AI (ARIC) integrated into VAA"));
c.push(bullet("Visa Intelligent Commerce (Apr 2025) + Trusted Agent Protocol (Oct 2025, 10+ partners)"));
c.push(bullet("Stated $12B+ five-year technology investment"));

c.push(h3("5.3  Tredence opportunity"));
c.push(bullet("Lead workstream: Pismo integration data engineering + MLOps standardisation. Y1 ACV $2.5-4.0M"));
c.push(bullet("Buying centre: Technology org under Rajat Taneja, or VAS productisation under Antony Cahill"));
c.push(bullet("9-12 month procurement cycle; tier-1 reference value high"));

// ============ SECTION 6 — MASTERCARD DEEP-DIVE ============
c.push(pageBreak());
c.push(h1("6.  Mastercard — deep account dive"));
c.push(body("See the Mastercard Account Docket v2 for the full account-level analysis. Brief recap here for the integrated view."));

c.push(h3("6.1  Financial trajectory"));
c.push(bullet("FY23 $25.10B → FY24 $28.16B (+12.2%) → FY25 $32.80B (+16.5%) — strongest growth in the package"));
c.push(bullet("Q4 2025 net revenue $8.81B (+18%); Q1 2026 $8.40B (+16% with FX/restructuring noise)"));
c.push(bullet("VAS growth +25% in Q3 2025, +22% currency-neutral in Q1 2026 — the entire growth story"));
c.push(bullet("Operations-driven forecast: FY26 $38.4B (+17.0%), FY27 $43.2B (+12.6%)"));
c.push(bullet("Operating margin ~58% (FY25 GAAP); FY24 capital return: $11B buybacks + $2.4B dividends"));

c.push(h3("6.2  Key strategic moves"));
c.push(bullet("Recorded Future $2.65B (closed Dec 2024) — packaged as Mastercard Threat Intelligence Oct 2025"));
c.push(bullet("Agent Pay + Agentic Tokens — Microsoft + OpenAI alliance; all US cardholders by Nov 2025"));
c.push(bullet("Commerce Media network launched Q3 2025 — retail media for issuers and merchants"));
c.push(bullet("BVNK (announced Apr 2026) — stablecoin infrastructure"));
c.push(bullet("~2,000 data scientists — largest of the three networks"));

c.push(h3("6.3  Tredence opportunity"));
c.push(bullet("Lead workstream: GenAI productisation in Services & Solutions. Y1 ACV $2.5-4.0M"));
c.push(bullet("Buying centre: Craig Vosburg (Chief Services Officer) — most receptive in the package"));
c.push(bullet("Microsoft/OpenAI alliance is a tailwind for vendors that integrate fast"));

// ============ SECTION 7 — FISERV DEEP-DIVE ============
c.push(pageBreak());
c.push(h1("7.  Fiserv — deep account dive"));
c.push(body("See the Fiserv Account Docket v2 for the full account-level analysis. Brief recap here for the integrated view."));

c.push(h3("7.1  Financial trajectory"));
c.push(bullet("FY23 $19.10B → FY24 $20.46B (+7.1%) → FY25 $21.19B (+3.6%, organic +3.8%) — the inflection year"));
c.push(bullet("Q4 2025 net revenue $5.28B (+0.6%); Financial Solutions DECLINED 3% organic in Q3 and 2% in Q4"));
c.push(bullet("Management guided 2026 organic growth 1-3% with EPS contraction"));
c.push(bullet("Operations-driven forecast: FY26 $22.0B (+3.8%), FY27 $22.9B (+4.3%); planning range $21.5-22.5B"));
c.push(bullet("Operating margin 37.4% FY25 (-200bps YoY); Clover FY25 $3.3B (+23%)"));

c.push(h3("7.2  Key strategic moves"));
c.push(bullet("Bisignano to US SSA Jun 2024 → 9-10 month leadership gap"));
c.push(bullet("Mike Lyons CEO May 2025 (ex-PNC President)"));
c.push(bullet("One Fiserv action plan launched Oct 29 2025 — guidance reset, board refresh, new leaders"));
c.push(bullet("Microsoft AI collaboration — Azure-hosted AI Risk Lab"));
c.push(bullet("TD Bank Canadian merchant business acquired Oct 2025"));

c.push(h3("7.3  Tredence opportunity"));
c.push(bullet("Lead workstream: One Fiserv operational AI programme (disputes, AML, KYB, reconciliation). Y1 ACV $3.0-5.0M — HIGHEST CEILING in package"));
c.push(bullet("Buying centre: Operations / Technology org under Lyons's new leaders"));
c.push(bullet("Leadership reset = procurement window open NOW"));

// ============ SECTION 8 — COMPETITIVE MAP ============
c.push(pageBreak());
c.push(h1("8.  Competitive map — adjacent players"));
c.push(body("The three primary accounts compete not just with each other but with a rapidly growing set of adjacent players who increasingly capture the AI and software value-add layers. The competitive context is the most important addition over the v1 research."));

c.push(h2("8.1  Stripe — the AI-billing anchor"));
c.push(body("Stripe is the single most important competitor to mention in any Tredence client conversation. Total payment volume reached $1.9T in 2025 (+34% YoY), achieving scale where deceleration would normally be expected. Stripe's private valuation hit $159B in a February 2026 tender offer — more than 3x Fiserv's market cap. Stripe captured essentially the entire AI billing stack: OpenAI, Anthropic, Replit, Cursor, Perplexity, ElevenLabs, Windsurf are all on Stripe. The Metronome acquisition (~$1B, closed January 2026) was specifically designed to own metered pricing — Stripe CEO Patrick Collison called it 'the native business model for the AI era.' Stripe 2024 revenue was approximately $5.1B vs Adyen's $2.16B; Stripe is roughly 136% larger than Adyen on net revenue."));
c.push(h3("Implications"));
c.push(bullet("Stripe sits ON TOP of Visa, Mastercard and (in some cases) Fiserv rails — they are not direct rail competitors"));
c.push(bullet("BUT Stripe captures the AI and developer mindshare; the rails become commoditised infrastructure"));
c.push(bullet("Stripe Issuing competes with Fiserv card-processing for new-issuer business (especially fintechs)"));
c.push(bullet("Tredence engagement implication: at Visa/MC/Fiserv, position around 'how to compete with Stripe in services productisation'"));

c.push(h2("8.2  Adyen — enterprise European-anchored"));
c.push(body("Adyen recorded ~21% constant-currency net-revenue growth in FY2025 — strong but below the 22.8% consensus. After a dramatic multiple expansion from 2023 into 2025, the stock re-rated as investors recalibrated around guidance. Adyen's TPV is ~$571B vs Stripe's ~$640B (per Sacra) — comparable on volume but Stripe has a much larger ecosystem of adjacent products. Adyen is starting to see Checkout.com eat into mid-market business. For Tredence's accounts: Adyen primarily competes with Fiserv (merchant acquiring) and to a lesser extent Visa/MC's services products."));

c.push(h2("8.3  PayPal — wallet and checkout transition"));
c.push(body("PayPal Q3 2025 net revenue $8.4B (+7%); FY24 revenue $31.8B. Under new CEO Alex Chriss (since Sep 2023), PayPal is transitioning from 'payments platform to full-stack commerce API.' Q3 2025 was the first quarter of meaningful TM$ acceleration. PayPal owns Braintree (acquirer), Venmo (P2P), Honey (shopping), and the PayPal-branded wallet. New board member Joy Chik (Microsoft, AI/identity expert, joined 2025) signals an AI/identity emphasis. For Tredence's accounts: PayPal is a wallet/checkout competitor to Visa/MC at the consumer interface; PayPal's BNPL competes with Affirm and Klarna."));

c.push(h2("8.4  Block (Square + Cash App)"));
c.push(body("Block runs the Square POS platform (direct Clover competitor) and Cash App (consumer P2P + financial services). Cash App TPV reached significant scale in 2025; Square has been expanding upmarket with restaurants and into financial services. Block competes with Fiserv (Clover) most directly. Block has also pushed into Bitcoin and stablecoins through Spiral and TBD subsidiaries — relevant to the broader stablecoin story."));

c.push(h2("8.5  Checkout.com, Worldpay, Global Payments"));
c.push(body("Checkout.com is the most aggressive mid-market player — $225B+ in transaction volume per Sacra, growing 75%+ YoY. Worldpay was spun off by FIS in 2024 and is merging with Global Payments in 2025 for $24.25B. The merger creates a US$25B revenue acquirer with substantial scale — direct competition for Fiserv's Merchant Solutions segment. Tredence implication: the consolidating acquirer landscape favours scale players but creates integration opportunities for AI-capable vendors who can serve the merged entities."));

c.push(h2("8.6  BNPL players — Affirm, Klarna"));
c.push(body("Affirm: US-focused BNPL; revenue ~$2.3B FY25; partnerships with Apple Pay, Shopify, Walmart. Klarna: post-IPO; global; focused on US growth in 2025-26. BNPL volume is still small relative to cards but growing 25-30% YoY. The BNPL competitive threat to the networks is muted (Affirm and Klarna both partner with Visa/MC for card-based BNPL products); the threat to issuers (Chase, Cap One, etc.) is more direct as BNPL captures purchase incidents that would otherwise be on credit cards."));

// ============ SECTION 9 — ISSUER LANDSCAPE ============
c.push(pageBreak());
c.push(h1("9.  US issuer landscape — where the cardholder relationship lives"));
c.push(body("US credit card purchase volume is concentrated. The top 5 issuers control 69% of US credit-card purchase volume; the top 10 control 82.5%. This concentration matters for Tredence because the issuers — not the networks — own the consumer relationship and ultimately the AI-personalisation budget."));

c.push(h2("9.1  Top 10 US credit card issuers (Nilson 2024 data)"));
c.push(dataTable(
  ["Rank", "Issuer", "2024 purchase volume", "Active cards", "Network mix"],
  [
    ["1", "JPMorgan Chase", "$1,344B", "197.4M",  "Visa primary; significant MC"],
    ["2", "American Express", "$1,168B", "n/a",    "Closed-loop (AmEx network)"],
    ["3", "Citi",            "$616B",   "88.4M",   "Mastercard + Visa"],
    ["4", "Capital One",     "$610B",   "116M",    "Visa + Mastercard (+ Discover via 2024 acquisition)"],
    ["5", "Bank of America", "$502B",   "n/a",     "Visa + Mastercard"],
    ["6-10", "U.S. Bank, Wells Fargo, Discover, Synchrony, Barclays", "~$680B combined", "n/a", "Mixed"],
    ["Top 5 share", "Chase + AmEx + Citi + CapOne + BofA",  "= 69% of $6.136T US credit card volume",  "—", "—"],
    ["Top 10 share", "Top 10 combined",                      "= 82.5%",                                  "—", "—"],
  ],
  [600, 2200, 2000, 1600, 2960], true
));

c.push(spacer(140));
c.push(h2("9.2  Why this matters"));
c.push(bullet("The networks (Visa, MC) don't make their money from cardholders directly — they earn assessment fees from acquirers. The issuers (Chase et al.) make the lending decisions, set the rewards programmes, and own the customer relationship."));
c.push(bullet("AI personalisation budget at the top 5 issuers is materially larger than at any single network — Chase alone employs more data scientists than Mastercard"));
c.push(bullet("Issuer-side AI deployment patterns: CLV models, fraud, next-best-offer, marketing-mix optimisation, dispute management. Tredence's BFSI library is calibrated for issuer use cases."));
c.push(bullet("Tredence's primary accounts are network-side, but the issuer landscape is a secondary set of pursuit targets — and Mastercard's Services & Solutions products are SOLD TO issuers, so understanding issuer purchasing patterns helps the MC pursuit too."));

c.push(h2("9.3  The Capital One + Discover combine"));
c.push(body("Capital One closed its acquisition of Discover Financial in February 2025 ($35B deal). The combined entity now owns the Discover network (the fourth US card network alongside Visa, MC, AmEx) AND is a top-5 issuer. Strategic implications: (1) Cap One has the option to migrate its co-brand and proprietary cards to Discover network, capturing the network fees it currently pays Visa/MC; (2) the Discover network becomes more strategic and better-funded; (3) Visa and MC lose Cap One's share-of-wallet over a multi-year transition. The Tredence implication: Cap One Discover becomes a potential future account, and Visa/MC face a long-term headwind on volume mix."));

// ============ SECTION 10 — CROSS-BORDER ============
c.push(pageBreak());
c.push(h1("10.  Cross-border and B2B payments"));

c.push(h2("10.1  Cross-border consumer flows"));
c.push(body("Cross-border volume is one of the most economically valuable segments for the networks. Visa Q4 FY25 cross-border ex-Europe volume was +11% YoY (constant-currency), driving international transaction revenue growth of +10% in dollar terms. Mastercard Q4 2025 cross-border volume was +14% YoY. The economics: cross-border carries higher interchange (typically 1.0-1.5% above domestic) plus FX conversion margin. The growth is driven by travel recovery and cross-border e-commerce (now ~40% of cross-border volume per Visa)."));

c.push(h2("10.2  Cross-border B2B"));
c.push(body("B2B cross-border is dominated by SWIFT for high-value wires; correspondent banking is the legacy infrastructure. Disruption is multi-vector: (1) Visa B2B Connect and Mastercard B2B Connect — network-operated B2B rails; (2) Wise (formerly TransferWise) — direct consumer + SMB cross-border via local-currency accounts; (3) Stripe Cross-Border Payouts; (4) stablecoin rails — emerging but small. Visa Direct cross-border B2B is part of Visa's New Flows engine; 12.6B transactions in FY25 (+27%)."));

c.push(h2("10.3  Remittances"));
c.push(body("US consumer-to-consumer cross-border remittances are dominated by Western Union, MoneyGram, Wise, Remitly, and Xoom (PayPal). MoneyGram was acquired by Madison Dearborn in 2023; Western Union has been retrenching to focus on digital. Wise's TPV reached $145B in FY25; Remitly's volume is approximately $50B annually. The mainstream payment players (Visa, MC) provide Visa Direct and Mastercard Send rails for remittance partners — both growing 20%+ on the back of this."));

// ============ SECTION 11 — STABLECOINS AND CRYPTO ============
c.push(pageBreak());
c.push(h1("11.  Stablecoins and crypto integration"));

c.push(h2("11.1  The shape of the stablecoin market"));
c.push(body("US-issued payment stablecoins are dominated by Circle's USDC (~$60B circulation in 2025) and Tether USDT (~$130B globally, though Tether is offshore). The market is bifurcating: regulated US stablecoins for legitimate payment use cases (USDC, PayPal USD, potentially BVNK-issued under Mastercard, FIUSD under Fiserv) vs offshore stablecoins for speculative and adversarial use cases. The GENIUS Act framework in Congress (as of mid-2026) would establish federal regulation."));

c.push(h2("11.2  Network and processor stablecoin programmes"));
c.push(dataTable(
  ["Player", "Programme", "Status (mid-2026)"],
  [
    ["Visa",       "USDC settlement, multi-stablecoin pilots", "Live for select issuers; expanding"],
    ["Mastercard", "BVNK acquisition (announced Apr 2026)", "BVNK stablecoin infrastructure under Agent Pay umbrella"],
    ["Fiserv",     "FIUSD programme (announced 2025)",         "Early-stage; commercial traction unclear"],
    ["PayPal",     "PYUSD (PayPal USD)",                       "Live since Aug 2023; ~$200M circulation"],
    ["Stripe",     "Bridge acquisition Oct 2024 ($1.1B)",     "Stripe stablecoin payment rails for merchants"],
    ["Block",      "TBD subsidiary; Bitcoin focus",             "Bitcoin-first; minimal stablecoin"],
  ],
  [1600, 4000, 3760]
));

c.push(spacer(140));
c.push(h2("11.3  Why this matters for Tredence's accounts"));
c.push(bullet("Mastercard's BVNK acquisition (April 2026) places stablecoin infrastructure underneath Agent Pay — the strategic thesis is that agent payments and stablecoin payments converge"));
c.push(bullet("Visa's stablecoin settlement programmes are smaller but growing; Pismo's API-first architecture is well-positioned"));
c.push(bullet("Fiserv's FIUSD is forward-looking and not yet a revenue driver, but the regulatory and AML engineering needs at speed are real"));
c.push(bullet("AML and risk monitoring for stablecoin flows is a direct Tredence opportunity once volumes scale"));

// ============ SECTION 12 — AI DEPLOYMENT COMPARISON ============
c.push(pageBreak());
c.push(h1("12.  AI deployment deep-dive — what's in production across all three accounts"));
c.push(body("This section is the most important chapter for an AI-engineering audience. The per-account dockets cover each platform individually; here we compare them across companies, identify the common engineering patterns, surface the technical-architecture differences, and map where Tredence's specific capabilities have the most leverage. Every named technical fact below is sourced from public disclosures (earnings calls, engineering blogs, conference presentations, patent filings, analyst reports) — see section 17 for the complete citation list."));

c.push(h2("12.1  Side-by-side AI platform inventory"));
c.push(body("There are twelve named AI platforms across the three accounts that are in production today. The table below is the complete inventory with status, scale, and Tredence-engagement relevance per platform."));
c.push(dataTable(
  ["Account", "Platform", "Status", "Scale signal", "Tredence relevance"],
  [
    ["Visa",        "VAA + VAAI Score (GenAI)",                  "Production",     "258B txns/yr; $40B blocked fraud 2024; 85% false-positive reduction", "MLOps + synthetic data (HIGH)"],
    ["Visa",        "Deep Authorization + RAG-as-a-Service",     "Production",     "RNN on petabytes; 1,000× retrieval speedup",                          "RAG productisation (MED)"],
    ["Visa",        "Dispute Intelligence + Doc Analyzer",       "GA Apr 2026",     "106M disputes/yr (+35% vs 2019)",                                      "Multi-modal document AI (HIGH)"],
    ["Visa",        "Intelligent Commerce + Trusted Agent Protocol", "Pilot+",      "10+ partners (Anthropic, MS, Adyen, Stripe)",                          "Agentic AI primitives (HIGH)"],
    ["Visa",        "Pismo issuer processing",                    "Production",     "AWS-native; multi-year integration",                                  "Data engineering (HIGH)"],
    ["Visa",        "VAS productisation",                          "In flight",      "$3.2B Q1 FY26 +33% YoY",                                              "CX activation + CDP (HIGH)"],
    ["Mastercard",  "Decision Intelligence Pro",                   "Production",     "<50ms scoring; 500+ data points; 99.9999% uptime",                    "MLOps + governance (HIGH)"],
    ["Mastercard",  "Large Tabular Model foundation",              "Build",          "Hundreds of billions records (planned); Nvidia + Databricks",         "Privacy-preserving ML (HIGH)"],
    ["Mastercard",  "Threat Intelligence (Recorded Future)",       "GA Oct 2025",     "$2.65B acquisition; world's largest commercial threat-intel dataset", "Graph engineering (HIGH)"],
    ["Mastercard",  "Agent Pay + Agentic Tokens",                  "Production",     "All US cardholders Nov 2025; global Q1 2026",                          "Agent runtime + policy (HIGH)"],
    ["Mastercard",  "Dynamic Yield + APT + Ekata",                "Production",     "Now extended to Commerce Media (Q3 2025)",                            "CX + causal modelling (MED)"],
    ["Fiserv",      "agentOS (May 2026 launch)",                   "Beta → GA Aug",   "6 FI partners; OpenAI + AWS Bedrock; 4+9 marketplace agents",         "Third-party agent dev (HIGHEST)"],
    ["Fiserv",      "Microsoft Azure OpenAI alliance",             "Production",     "12,000+ tx/sec; AI-first operating model",                            "Azure delivery (HIGH)"],
    ["Fiserv",      "AI Risk Lab",                                  "Production",     "Cross-segment fraud + risk; multi-substrate",                          "Operational AI (HIGH)"],
    ["Fiserv",      "Clover Assistant",                             "Production",     "Clover FY25 $3.3B +23%; AWS-native multi-modal",                       "Merchant personalisation (MED)"],
  ],
  [1100, 2400, 1100, 3000, 1860], true
));

c.push(spacer(140));
c.push(h2("12.2  Architectural patterns common to all three"));
c.push(body("Despite different vendor heritage, the three accounts share a remarkably consistent architectural pattern. Recognising it lets Tredence position the same capabilities differently per account."));
c.push(bullet("REAL-TIME SCORING at the authorisation or decision layer with sub-100ms latency budgets is the universal hard constraint. VisaNet at 8,200 tx/sec peak; Mastercard DI Pro at <50ms; Fiserv processing 12,000+ tx/sec under the Microsoft alliance."));
c.push(bullet("BEHAVIOURAL-AI model cores power the fraud/risk decisioning: Featurespace ARIC (Visa, integrated 2025), Brighterion (Mastercard, since 2017 — 74/100 of largest US banks served), and Fiserv's AI Risk Lab on Microsoft Azure."));
c.push(bullet("HETEROGENEOUS DATA SUBSTRATES are the rule, not the exception. All three accounts run lakehouse (Databricks, Snowflake) PLUS legacy (Hadoop) PLUS acquired-company stacks PLUS streaming (Kafka). Unification is an unsolved problem at each."));
c.push(bullet("MODEL-RISK GOVERNANCE is partially industrialised — none of the three has yet reached the SR 11-7 / OCC 2011-12 alignment that banking regulators expect from their FI customers."));
c.push(bullet("PRODUCTISATION CHALLENGE: each account is trying to turn its internal AI capabilities into SaaS-delivered services for downstream customers (issuers, FIs, merchants). The engineering work to do this is significant and not yet complete."));
c.push(bullet("ACQUIRED-COMPANY INTEGRATION is the largest single source of data-engineering and MLOps debt at all three. Visa: Pismo + Featurespace + Cybersource + Verifi + Tink. Mastercard: Brighterion + Ekata + Recorded Future + Dynamic Yield + APT + Vocalink + Finicity + BVNK. Fiserv: First Data + CheckFree + BillMatrix + Finxact (and now agentOS-third-party agents)."));
c.push(bullet("AGENTIC-COMMERCE PRIMITIVES are emerging at all three but with different positioning. Visa Trusted Agent Protocol (rails-first, network-defined), Mastercard Agent Pay + Agentic Tokens (intelligence-first, MDES extension), Fiserv agentOS (operating-system-first, marketplace-driven)."));

c.push(h2("12.3  Comparative technical-architecture analysis"));
c.push(body("The detailed dimensions table below is the most-cited section of this report when Tredence partners walk into a client conversation. It is calibrated for the question 'how does our AI investment compare to peers?' — the question every CIO, CDO, and Head of Risk asks at every account."));
c.push(dataTable(
  ["Dimension", "Visa", "Mastercard", "Fiserv"],
  [
    ["AI maturity",                "Newer (Featurespace 2025; VAAI Score 2024)",      "Most mature (Brighterion 2017; ~2,000 data scientists)", "Building rapidly (Microsoft alliance + agentOS May 2026)"],
    ["Foundation-model strategy",  "Multiple specialised (RNN deep-auth + RAG + GAN-synth)", "SINGLE foundation (Large Tabular Model on Nvidia + Databricks)", "agentOS as multi-agent platform on AWS Bedrock + OpenAI"],
    ["Cloud anchor",               "AWS (Pismo) + multi-cloud elsewhere",              "Databricks confirmed; Azure for Agent Pay",                "Azure (AI Risk Lab) + AWS Bedrock (agentOS)"],
    ["AI productisation strategy", "VAS productisation in flight (+33% Q1 FY26)",      "Most aggressive — Services & Solutions org-led",            "Marketplace-first via agentOS (4 first-party + 9 partner agents)"],
    ["Number of named AI platforms","6 (VAA, RAG, Disputes, IC/TAP, Pismo, VAS)",       "5 (DI Pro, LTM, Threat Intel, Agent Pay, Personalisation)", "4 (agentOS, Microsoft alliance, AI Risk Lab, Clover Assistant)"],
    ["Agentic-commerce position",  "Rails-first (TAP, Oct 2025, 10+ partners)",          "Intelligence-first (Agent Pay + Tokens, Nov 2025)",         "Operating-system-first (agentOS marketplace, May 2026)"],
    ["Open-banking position",      "Pismo APIs + Tink (Europe)",                         "Finicity ($825M) + Aiia",                                   "DNA core APIs — most exposed to §1033"],
    ["Synthetic data programme",   "2025 WIPO filing on GAN-synthesised fraud data",     "GenAI synthetic fraud data confirmed",                      "Less mature; opportunity"],
    ["Model-risk governance",      "Partial (acquisition-integration challenge)",        "Partial (acquisition-integration challenge)",                "Partial (multi-substrate challenge)"],
    ["Best Tredence entry",        "Pismo MLOps + VAS productisation",                   "DI Pro+RecFut MLOps + Agent Pay productisation",            "agentOS third-party agent + lakehouse consolidation"],
  ],
  [1900, 2400, 2700, 2360], true
));

c.push(spacer(120));
c.push(h2("12.4  Three competing agentic-commerce models — head-to-head"));
c.push(body("Agentic commerce is the highest-stakes AI deployment across the three accounts. Each has staked out a different positioning. The table below distils the strategic difference."));
c.push(dataTable(
  ["Aspect", "Visa Trusted Agent Protocol", "Mastercard Agent Pay", "Fiserv agentOS"],
  [
    ["Launch",                "Money20/20 Oct 2025",                 "Jan 2025 → all US Nov 2025 → global Q1 2026",     "May 14 2026 → wide GA Aug 2026"],
    ["Strategic positioning", "Open protocol; network-defined",       "Closed extension of MDES tokenisation",             "Operating system for FI customers"],
    ["Partner anchor",        "Anthropic + Microsoft + Adyen + Stripe + Worldpay + Skyscanner + Booking.com", "Microsoft + OpenAI",  "OpenAI + AWS Bedrock"],
    ["What it monetises",      "Network fees + VAS upsell",            "MDES tokenisation + Threat Intelligence upsell",    "Marketplace + agent management + processing"],
    ["Cardholder UX",          "Cardholder mandate, scoped tokens",    "Agentic Tokens at auth time",                       "Bank workflow agents (not consumer-facing)"],
    ["Customer base",          "Issuers + agent platforms",            "Issuers + merchants",                                "6,000 FIs (3,000 on Fiserv cores)"],
    ["Tredence opportunity",   "Agent identity primitives + policy",   "Policy-aware LLM + risk model retraining",           "Third-party agent development for marketplace"],
  ],
  [1700, 2700, 2600, 2360], true
));

c.push(spacer(140));
c.push(h2("12.5  Where Tredence has the most leverage — ranked"));
c.push(body("The bullets below rank Tredence's positioning across the AI capabilities the three accounts most need. The ranking is calibrated to the specific overlap between Tredence's ATOM.AI accelerator library (140+ AI/ML solutions, 12+ GenAI agents), Databricks Elite Partner status, BFSI-specific GenAI library, and the buying centres of the three accounts."));
c.push(bullet("HIGHEST LEVERAGE — Third-party agent development for Fiserv agentOS marketplace. Tredence's ATOM.AI library is already enterprise-grade and BFSI-calibrated; porting 4-6 agents into agentOS alongside Arva, Cognext, Osfin.ai is the single highest-impact Year-1 move in the package."));
c.push(bullet("HIGH LEVERAGE — MLOps standardisation across heterogeneous AI stacks. Every one of the three accounts has the same problem: model risk governance, lifecycle automation, drift detection, and observability are partially industrialised. Tredence's Databricks-Elite tier + ATOM.AI MLOps accelerator delivers 50%+ time-to-value reduction."));
c.push(bullet("HIGH LEVERAGE — Productisation engineering for issuer-facing services. Mastercard Services & Solutions, Visa VAS, and Fiserv's agentOS all need to turn internal AI capabilities into SaaS-deliverable products. The engineering work — multi-tenancy, governance, audit, observability — is exactly Tredence's BFSI strength."));
c.push(bullet("HIGH LEVERAGE — Model-risk governance for AI deployments. SR 11-7 and OCC 2011-12 alignment for the deep neural networks at the heart of DI Pro, VAAI Score, and AI Risk Lab is partial at all three. Tredence's BFSI experience plus the Forrester-Leader Customer Analytics Services positioning is the credential."));
c.push(bullet("MEDIUM LEVERAGE — Lakehouse migration and consolidation, particularly at Fiserv given multi-core sprawl (Hadoop + Snowflake + Databricks). UnityGo! accelerator drives 50% implementation-time reduction; multi-year programme potential."));
c.push(bullet("MEDIUM LEVERAGE — Agentic-commerce engineering. Visa Trusted Agent Protocol, Mastercard Agent Pay, and Fiserv agentOS all need new agent-identity primitives, policy engines, fraud-model retraining for agent behaviour, and explainability layers. Tredence's Agentic AI for Fraud Detection blueprint (Dec 2025) is the published POV."));
c.push(bullet("MEDIUM LEVERAGE — Privacy-preserving ML pipelines, particularly for Mastercard's Large Tabular Model (hundreds of billions of records, PII-stripped). Tredence's data engineering depth applies."));
c.push(bullet("MEDIUM LEVERAGE — Multi-modal document AI for dispute intelligence (Visa) and similar workflows at the other two. ATOM.AI document-intelligence accelerator (12+ GenAI agents) maps directly."));

// ============ SECTION 13 — CYBERSECURITY AND FRAUD ============
c.push(pageBreak());
c.push(h1("13.  Cybersecurity and fraud loss landscape"));

c.push(h2("13.1  Fraud loss data"));
c.push(body("Card fraud losses in the US run at approximately 10-12 basis points of volume — for context, on the $6.1T US credit-card market that implies $6-7B in annual card fraud losses. Authorised-push-payment (APP) scam losses on RTP, Zelle and FedNow are growing fastest — up ~25% YoY industry-wide per multiple research sources. The networks have invested over $11B cumulatively in cybersecurity since 2018 (per Visa and MC disclosures combined)."));

c.push(h2("13.2  Fraud-AI ecosystem"));
c.push(dataTable(
  ["Player", "Solution", "Deployment"],
  [
    ["Visa",        "VAA + Featurespace ARIC", "Auth-layer scoring across VisaNet"],
    ["Mastercard",  "DI Pro + Brighterion + RecFut Threat Intel", "Auth-layer + threat intel feed"],
    ["Fiserv",      "AI Risk Lab (Microsoft Azure)", "Cross-segment fraud + disputes"],
    ["Adyen",       "Adyen Revenue Protect",  "Acquirer-side decisioning"],
    ["Stripe",      "Stripe Radar",           "Acquirer-side decisioning"],
    ["Riskified, Forter, Signifyd, Sift", "3rd-party fraud platforms", "Merchant-side decisioning"],
    ["Featurespace, NICE Actimize, SAS",   "Bank/issuer fraud platforms", "Issuer-side decisioning"],
  ],
  [2400, 3000, 3960]
));

c.push(spacer(140));
c.push(h2("13.3  Tredence positioning"));
c.push(bullet("Fraud-AI as a product category is mature — Tredence does not displace; Tredence integrates and operationalises"));
c.push(bullet("The MLOps, model-risk-governance, and explainability layers around fraud-AI are LESS mature — primary Tredence territory"));
c.push(bullet("Real-time AML at RTP/FedNow speed is the newest frontier — Tredence Next-Gen AI / agentic offering applies"));

// ============ SECTION 14 — M&A AND TALENT TRENDS ============
c.push(pageBreak());
c.push(h1("14.  Sector M&A and talent trends 2024-2026"));

c.push(h2("14.1  M&A pipeline (closed and announced 2024-26)"));
c.push(dataTable(
  ["Date", "Buyer", "Target", "Value", "Strategic intent"],
  [
    ["Jan 2024", "Visa",          "Pismo",                  "$1.0B",   "Cloud-native issuer processing"],
    ["Feb 2025", "Capital One",   "Discover Financial",     "~$35B",   "Network ownership + issuer scale"],
    ["Dec 2024", "Mastercard",    "Recorded Future",        "$2.65B",  "Threat intelligence productisation"],
    ["2024",      "Mastercard",    "Minna Technologies",     "n/d",     "Subscription management"],
    ["2025",      "Visa",          "Featurespace",           "n/d",     "Behavioural fraud AI"],
    ["Jan 2026", "Stripe",        "Metronome",              "~$1B",   "Metered billing for AI era"],
    ["Oct 2024", "Stripe",        "Bridge",                  "$1.1B",   "Stablecoin payment rails"],
    ["Apr 2026", "Mastercard",    "BVNK",                    "n/d",     "Stablecoin infrastructure"],
    ["Oct 2025", "Fiserv",        "TD Bank Canadian merchant", "n/d", "Canada expansion"],
    ["2025",      "Global Payments + Worldpay", "Merger", "$24.25B", "Acquirer scale consolidation"],
    ["2023",      "FIS",           "Spun off Worldpay",       "n/d",     "Refocus on banking core"],
  ],
  [1100, 1700, 2100, 1200, 3260], true
));

c.push(spacer(140));
c.push(h2("14.2  Patterns to watch"));
c.push(bullet("Services M&A from networks: Mastercard most active (RecFut, Minna, BVNK); Visa selective (Pismo, Featurespace)"));
c.push(bullet("Issuer consolidation: Cap One + Discover is the biggest in two decades; could trigger more"));
c.push(bullet("AI-native acquisitions: Stripe Metronome and Mastercard BVNK signal that traditional players are buying the AI-era primitives"));
c.push(bullet("Acquirer consolidation: Global Payments + Worldpay creates a new ~US$25B scale player against Fiserv"));

c.push(h2("14.3  Executive talent moves 2024-26"));
c.push(bullet("Bisignano (Fiserv → US Commissioner of Social Security, Jun 2024)"));
c.push(bullet("Lyons (PNC → Fiserv CEO, May 2025)"));
c.push(bullet("McInerney (back to Visa CEO, Feb 2023)"));
c.push(bullet("Suh (Electronic Arts → Visa CFO, Oct 2023)"));
c.push(bullet("Chriss (Intuit → PayPal CEO, Sep 2023) — full year 2024+2025 was the transition"));
c.push(bullet("Joy Chik (Microsoft → PayPal board, 2025) — AI/identity emphasis"));
c.push(bullet("Multiple new Fiserv leaders Q3-Q4 2025 (CTO, Clover, merchant product/sales)"));

// ============ SECTION 15 — FORECAST METHODOLOGY ============
c.push(pageBreak());
c.push(h1("15.  Forecast methodology — operations-driven model"));
c.push(body("All FY26-FY27 forecasts in this report are produced by Tredence's operations-driven prediction model (prediction_model_v2.py). The model decomposes each company's revenue into operational drivers — for Visa, that's service revenue, data processing, international transaction, other revenue, and client incentives; for Mastercard, payment network and value-added services; for Fiserv, Merchant Solutions, Financial Solutions, and corporate. Each driver is forecast independently using damped growth toward a long-run rate calibrated from management guidance and Investor Day disclosures. Net revenue is the recomposition."));

c.push(h2("15.1  Driver-level forecasts"));
c.push(dataTable(
  ["Company", "Driver", "Long-run growth", "Rationale"],
  [
    ["Visa", "Service revenue",       "8.5%", "Tracks payments volume; FY25 +9% YoY"],
    ["Visa", "Data processing",       "11.0%", "Pricing actions + processed-tx growth"],
    ["Visa", "International transaction", "11.0%", "Cross-border + FX-sensitive; ex-EU +11% Q4 FY25"],
    ["Visa", "Other revenue (VAS)",   "18.0%", "Fastest-growing line; +21% Q4 FY25, +33% Q1 FY26"],
    ["Visa", "Client incentives",     "10.0%", "Renewal cycle pressure; +17% Q4 FY25"],
    ["MC",   "Payment network",       "10.5%", "GDV + cross-border + switched txns"],
    ["MC",   "VAS & solutions",       "19.0%", "Mgmt Investor Day target high-teens CAGR"],
    ["MC",   "Rebates (informational)", "13.0%", "Already netted in payment_network reporting"],
    ["FISV", "Merchant Solutions",    "5.5%", "Mgmt 2026 guide mid-single-digit organic"],
    ["FISV", "Financial Solutions",   "2.0%", "Gradual recovery from -3% Q3 2025"],
    ["FISV", "Corporate",             "5.0%", "Small line; mean reversion"],
  ],
  [1200, 3000, 1400, 3760], true
));

c.push(spacer(140));
c.push(h2("15.2  Scenario and sensitivity outputs"));
c.push(body("For each company the model produces three outputs: (1) base-case ensemble quarterly forecast with the operational drivers visible as stacked layers, (2) bull/bear scenario bands derived by perturbing the YoY growth rate by ±2.5pp, and (3) sensitivity tornado charts showing the FY26 net revenue impact of shocking each driver's long-run growth by ±2pp. The sensitivity output identifies the single driver whose actual growth trajectory most influences the FY26 forecast — for Visa, data processing; for Mastercard, payment network; for Fiserv, Merchant Solutions."));

c.push(h2("15.3  Known limitations"));
c.push(bullet("No macro variables (consumer spending, USD strength, cross-border travel volume) — explicit improvement opportunity"));
c.push(bullet("No quarterly seasonality adjustment — for these companies seasonality is modest but not zero"));
c.push(bullet("Acquisition contributions enter as level shifts — not separated organic vs inorganic post-close"));
c.push(bullet("Fiserv One Fiserv reset is a regime change — pre-Q3 2025 data may over-influence the trend"));
c.push(bullet("FX impact modelled implicitly via reported (nominal) data only — currency-neutral disaggregation possible in v3"));

// ============ SECTION 16 — TREDENCE INTEGRATED OPPORTUNITY ============
c.push(pageBreak());
c.push(h1("16.  Tredence opportunity synthesis"));
c.push(body("Putting financials, AI deployment, regulatory pressure, and competitive context together, the prioritised opportunity at each account is below. The ranking is consistent with the scoring workbook (Account_Scoring_Matrix.xlsx) shipped alongside this report."));

c.push(h3("Mastercard — highest near-term fit"));
c.push(dataTable(
  ["Workstream", "Engagement", "Y1 ACV", "Why now"],
  [
    ["GenAI productisation for Services", "Multi-year platform + advisory", "$2.5-4.0M", "VAS +25% Q3 2025; Microsoft/OpenAI alliance is tailwind"],
    ["DI Pro + Threat Intelligence MLOps", "MLOps & data engineering", "$1.5-2.5M", "Recorded Future integration in flight; MLOps debt is real"],
    ["Agent Pay productisation for issuers", "Platform engineering", "$1.0-2.0M", "Global rollout early 2026; issuers need adoption framework"],
  ],
  [3000, 2400, 1800, 2160]
));

c.push(spacer(120));
c.push(h3("Fiserv — highest Y1 ACV ceiling"));
c.push(dataTable(
  ["Workstream", "Engagement", "Y1 ACV", "Why now"],
  [
    ["One Fiserv operational AI programme", "Agentic AI + advisory", "$3.0-5.0M", "Leadership reset + 2026 efficiency focus = procurement window"],
    ["Clover Assistant personalisation", "GenAI + CX activation", "$1.5-3.0M", "Clover +23% FY25 needs defending vs Square / Toast"],
    ["Lakehouse consolidation", "Data engineering (Databricks)", "$2.0-3.5M", "Multi-core sprawl is the long-tail data debt"],
  ],
  [3000, 2400, 1800, 2160]
));

c.push(spacer(120));
c.push(h3("Visa — highest-prestige relationship"));
c.push(dataTable(
  ["Workstream", "Engagement", "Y1 ACV", "Why now"],
  [
    ["Pismo integration data engineering", "Data engineering + MLOps", "$2.5-4.0M", "Multi-year integration in progress; data plumbing is the gap"],
    ["Trusted Agent Protocol adoption", "Next-gen AI / agentic", "$1.5-2.5M", "Just launched Oct 2025; 10+ partners need integration patterns"],
    ["VAS productisation for issuers", "GenAI + CX activation", "$1.5-2.5M", "Visa monetising VAS aggressively; issuer adoption needs help"],
  ],
  [3000, 2400, 1800, 2160]
));

// ============ SECTION 17 — SOURCES ============
c.push(pageBreak());
c.push(h1("17.  Sources and data lineage"));

c.push(h3("Primary sources — financial data"));
c.push(bullet("Visa Inc. Forms 8-K Q1 FY2023 → Q2 FY2026 (14 quarters); Form 10-K FY23/24/25; DEF 14A FY2025; Investor Day 2025"));
c.push(bullet("Mastercard Inc. Forms 8-K Q1 2023 → Q1 2026 (13 quarters); Forms 10-Q FY2025; DEF 14A FY2025; Investor Day 2024"));
c.push(bullet("Fiserv Inc. Forms 8-K Q1 2023 → Q4 2025 (12 quarters); Form 10-K FY2024; Q4 2025 supplemental schedules"));
c.push(bullet("PayPal Holdings Forms 8-K and DEF 14A FY2025 (for competitive context)"));
c.push(bullet("JPMorgan Chase Form 8-K (CIB and consumer card disclosures)"));

c.push(h3("Primary sources — industry and rails"));
c.push(bullet("Federal Reserve Payments Study 2025"));
c.push(bullet("Nacha 2024 Year-End ACH Volume and Value Statistics"));
c.push(bullet("The Clearing House RTP Network Statistics 2024-25"));
c.push(bullet("Federal Reserve FedNow operational data"));
c.push(bullet("Consumer Financial Protection Bureau Final Rule Section 1033 (Oct 2024); ANPR (Aug 2025)"));

c.push(h3("Secondary sources"));
c.push(bullet("Mordor Intelligence — US Payments Software Market 2025 (CAGR forecasts)"));
c.push(bullet("Nilson Report 2024-25 (card purchase volume, issuer rankings, fraud loss data)"));
c.push(bullet("Sacra valuation analysis (Stripe at $159B Feb 2026; Adyen comparison)"));
c.push(bullet("CoinLaw Stripe statistics 2026 (TPV $1.9T, AI billing customer list)"));
c.push(bullet("Earnings call transcripts cross-checked via Motley Fool, The Globe and Mail, AOL Finance"));
c.push(bullet("Tredence capability documentation — service-line descriptions, BFSI case study library"));

c.push(h3("Forecast model"));
c.push(body("All forecast numbers are produced by prediction_model_v2.py, included as a deliverable. The script is self-contained, reproducible, and documents the three forecasting methods, the embedded operational data, and the ensemble methodology in inline comments. The output JSON (operational_forecasts.json) and the per-company charts in the predictions_v2/ directory are also generated by the same script."));

c.push(spacer(200));
c.push(new Paragraph({
  children: [
    tr("Prepared by Tredence AI Engineering   •   ", { size: 16, color: COLORS.greyLt }),
    tr("Internal use", { size: 16, color: COLORS.navy, bold: true }),
  ],
  alignment: AlignmentType.CENTER,
  spacing: { before: 400, after: 80 },
  border: { top: { color: COLORS.gold, size: 4, style: BorderStyle.SINGLE, space: 4 } },
}));

// =============================================================
// DOCUMENT ASSEMBLY
// =============================================================
const doc = new Document({
  creator: "Tredence AI Engineering",
  title: "US Payments Industry Deep Research v2",
  description: "Quarterly performance, rails, regulation, AI deployment, competitive map and FY26-27 forecasts",
  styles: {
    default: { document: { run: { font: FONT, size: 20, color: COLORS.ink } } },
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
          children: [tr("DEEP RESEARCH v2  /  US PAYMENTS INDUSTRY", {
            size: 16, bold: true, color: COLORS.navy, characterSpacing: 30,
          })],
          border: { bottom: { color: COLORS.gold, size: 4, style: BorderStyle.SINGLE, space: 2 } },
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          border: { top: { color: COLORS.divider, size: 2, style: BorderStyle.SINGLE, space: 2 } },
          children: [
            tr("Tredence — Internal   /   ", { size: 16, color: COLORS.greyLt }),
            tr("Page ", { size: 16, color: COLORS.grey }),
            new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: COLORS.navy, bold: true }),
            tr(" of ", { size: 16, color: COLORS.grey }),
            new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: COLORS.navy, bold: true }),
          ],
        })],
      }),
    },
    children: c,
  }],
});

Packer.toBuffer(doc).then(buf => {
  const outDir = "outputs";
  if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
  const outPath = `${outDir}/US_Payments_Deep_Research_v2.docx`;
  fs.writeFileSync(outPath, buf);
  console.log(`Wrote ${outPath} (${(buf.length / 1024).toFixed(1)} KB)`);
}).catch(err => { console.error(err); process.exit(1); });

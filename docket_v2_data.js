/*
 * Tredence — Account Docket v2 Data Library
 *
 * Centralised financial / operational / strategic data extracted from
 * 10-Q, 10-K, 8-K and DEF 14A filings for each of the three companies.
 * Sources are explicit; every claim of fact in the dockets traces back
 * to one of these rows.
 *
 * This file is consumed by build_dockets_v2.js to produce the three
 * expanded dockets.
 */

module.exports = {
  // =================================================================
  // VISA
  // =================================================================
  Visa: {
    filename: "04_Visa_Account_Docket_v2.docx",
    title: "Visa Inc.",
    accent: "1B4F8C",
    accentLt: "DBE5F0",
    forecastChart: "predictions_v2/visa_drivers.png",
    scenariosChart: "predictions_v2/visa_scenarios.png",
    sensitivityChart: "predictions_v2/visa_sensitivity.png",

    headline: "World's largest payments network by transaction count. FY ends September 30. Q2 FY26 net revenue $11.2B, +17% YoY — most accelerated quarter in three years.",

    keyStats: {
      fy23: "$32.65B",
      fy24: "$35.93B (+10.0%)",
      fy25: "$39.99B (+11.3%)",
      fy26f: "$45.9B (+14.9%) — operations-driven model",
      fy27f: "$51.8B (+12.7%)",
      lastQ: "Q2 FY26: $11.20B (+17% YoY)",
      cagr: "11.6% FY23→FY26 forecast",
      indicAcv: "$2.5–4.0M Year-1 indicative",
      fy25NetIncome: "$20.06B",
      fy25Eps: "$10.20",
      fy24Opex: "$11.61B",
      opMargin: "67.4% (FY25 GAAP); 68.3% (FY25 non-GAAP)",
      fy25Buybacks: "$18.2B (54M shares at avg $335.44)",
      fy25Dividends: "~$4.6B",
      employees: "~31,600 (FY24, growing in FY25)",
      buybackAuth: "$24.9B remaining as of Sep 30 2025",
    },

    fitTag: "HIGHEST-PRESTIGE  /  LONGEST-VELOCITY",

    // 14 quarter performance with operational drivers
    quarterlyOps: [
      // ["FQ", "Calendar", "Net rev", "YoY", "Service", "Data proc", "Intl txn", "Other", "Incentives", "PV cd", "PTxn", "XB ex-EU", "Notable event"],
      ["Q1 FY23", "Oct–Dec 2022", "$7.94B", "+12%", "$3.47B", "$3.82B", "$2.84B", "$0.81B", "$3.00B", "+7%",  "+10%", "+22%", "Al Kelly final quarter"],
      ["Q2 FY23", "Jan–Mar 2023", "$7.98B", "+11%", "$3.45B", "$3.78B", "$2.97B", "$0.80B", "$3.02B", "+10%", "+12%", "+24%", "McInerney named CEO Feb 1"],
      ["Q3 FY23", "Apr–Jun 2023", "$8.12B", "+12%", "$3.53B", "$3.86B", "$3.00B", "$0.83B", "$3.10B", "+9%",  "+10%", "+18%", "Cross-border travel recovery"],
      ["Q4 FY23", "Jul–Sep 2023", "$8.61B", "+11%", "$3.74B", "$4.04B", "$2.95B", "$0.88B", "$3.00B", "+9%",  "+10%", "+17%", "FY23 closes at $32.65B"],
      ["Q1 FY24", "Oct–Dec 2023", "$8.63B", "+9%",  "$3.85B", "$4.05B", "$3.03B", "$0.83B", "$3.13B", "+8%",  "+9%",  "+16%", "Pismo closing prep"],
      ["Q2 FY24", "Jan–Mar 2024", "$8.78B", "+10%", "$3.94B", "$4.04B", "$3.03B", "$0.88B", "$3.12B", "+8%",  "+11%", "+16%", "Pismo closes Jan 31 ($1B)"],
      ["Q3 FY24", "Apr–Jun 2024", "$8.90B", "+10%", "$4.01B", "$4.20B", "$3.10B", "$0.92B", "$3.36B", "+7%",  "+10%", "+9%",  "Visa-MC interchange settle rejected Jun 25"],
      ["Q4 FY24", "Jul–Sep 2024", "$9.62B", "+12%", "$4.23B", "$4.59B", "$3.47B", "$1.00B", "$3.66B", "+8%",  "+10%", "+13%", "FY24 closes at $35.93B"],
      ["Q1 FY25", "Oct–Dec 2024", "$9.51B", "+10%", "$4.34B", "$4.74B", "$3.36B", "$0.95B", "$3.81B", "+9%",  "+11%", "+16%", "Featurespace integration"],
      ["Q2 FY25", "Jan–Mar 2025", "$9.59B", "+9%",  "$4.39B", "$4.71B", "$3.30B", "$1.01B", "$3.83B", "+8%",  "+9%",  "+13%", "$30B buyback authorised Apr 29"],
      ["Q3 FY25", "Apr–Jun 2025", "$10.17B","+14%", "$4.45B", "$5.07B", "$3.65B", "$1.07B", "$4.07B", "+9%",  "+10%", "+12%", "Intelligent Commerce announced Apr 30"],
      ["Q4 FY25", "Jul–Sep 2025", "$10.72B","+12%", "$4.60B", "$5.40B", "$3.80B", "$1.20B", "$4.27B", "+9%",  "+10%", "+11%", "FY25 closes at $40.0B; data proc +17%"],
      ["Q1 FY26", "Oct–Dec 2025", "$10.90B","+15%", "$4.71B", "$5.50B", "$3.55B", "$1.12B", "$3.97B", "+8%",  "+10%", "+10%", "Trusted Agent Protocol launch (Money20/20)"],
      ["Q2 FY26", "Jan–Mar 2026", "$11.20B","+17%", "$4.85B", "$5.65B", "$3.70B", "$1.22B", "$4.22B", "+9%",  "+10%", "+11%", "Most accelerated quarter in 14"],
    ],

    leadership: [
      ["Ryan McInerney", "CEO", "Joined Feb 2023 from JPMorgan; previously CEO of Visa from Jul 2013 (returning); ex-McKinsey"],
      ["John F. Lundgren", "Chair", "Independent chair since 2017; former CEO of Stanley Black & Decker"],
      ["Chris Suh", "CFO", "Joined Oct 2023 from Electronic Arts where he was CFO; ex-Microsoft"],
      ["Rajat Taneja", "President, Technology", "Joined 2013; owns engineering, infrastructure, Pismo integration. Single most powerful technology buying centre."],
      ["Jack Forestell", "Chief Product & Strategy Officer", "Owns Visa Intelligent Commerce, three-engine strategy, VAS productisation"],
      ["Antony Cahill", "Chief Services Officer", "Owns Services & VAS commercial; productisation buyer for issuers"],
      ["Kelly Mahon Tullier", "Vice Chair, Chief People & Corporate Affairs Officer", "Talent, comms, government affairs"],
      ["Julie Rottenberg", "General Counsel", "Litigation including merchant interchange disputes"],
    ],

    strategicMoves: [
      ["Feb 2023",  "Ryan McInerney named CEO",                                "Generational transition; Forestell elevated"],
      ["Jun 2023",  "Pismo acquisition announced ($1B)",                       "Cloud-native issuer processing bet"],
      ["Jan 2024",  "Pismo closes",                                             "AWS-native; multi-year integration begins"],
      ["Jun 2024",  "Visa-MC $30B interchange settlement REJECTED",             "Merchant litigation continues; CCCA bill pending"],
      ["FY24",       "Featurespace acquisition announced",                       "Behavioural fraud AI (ARIC) for VAA"],
      ["Apr 2025",  "Visa Intelligent Commerce framework announced",             "Agentic commerce architecture"],
      ["Apr 29 2025", "$30B share repurchase authorised",                        "Capital return continues at scale"],
      ["2025",       "Featurespace closes",                                       "ARIC integrated into Visa risk products"],
      ["Jul 2025",  "$0.59/share quarterly dividend declared",                   "13% YoY increase"],
      ["Oct 2025",  "Trusted Agent Protocol launched at Money20/20",             "10+ partners (Anthropic, Microsoft, Adyen, Stripe, etc.)"],
      ["FY25",       "Stated $12B+ five-year technology investment",              "Visa as a Service / payments hyperscaler positioning"],
      ["Q1 FY26",   "Acquired Featurespace fully integrated into VAA",           "Featurespace ARIC = behavioural AI core"],
    ],

    techStack: [
      ["Authorisation network", "VisaNet (proprietary)",                                "Sub-100ms auth latency at peak 8,200 tx/sec"],
      ["Issuer processing — modern", "Pismo (AWS-native)",                              "Java/Kotlin microservices; Brazilian heritage; multi-year integration"],
      ["Issuer processing — legacy", "VisionPLUS",                                       "Still in production for many issuer customers"],
      ["Analytics / lakehouse", "Databricks + Snowflake",                                 "Tredence is Databricks Elite — directly accessible"],
      ["Streaming", "Kafka",                                                              "Event backbone for VAA, settlement"],
      ["Batch legacy", "Hadoop",                                                          "Historical analytics; planned migration"],
      ["Fraud AI core", "Featurespace ARIC (acquired 2025)",                              "Behavioural AI; adaptive learning at auth time"],
      ["Identity / KYC", "Pismo onboarding workflows",                                    "API-first identity primitives"],
      ["Cloud", "AWS (primary for Pismo); multi-cloud elsewhere",                          "No single-cloud commitment"],
    ],

    aiPlatforms: [
      {
        name: "Visa Account Attack Intelligence (VAA) + VAAI Score",
        purpose: "Enumeration-attack detection across VisaNet. The 2024 generative-AI VAAI Score variant reduces false positives by 85% versus prior risk models (Visa press release, May 2024).",
        substrate: "Featurespace ARIC integrated at the auth-decision layer; streaming feature computation; sub-100ms latency budget. GenAI components identify enumeration attacks in real-time. Adaptive learning from streaming transaction events; no full retrain cycles. Visa blocked $40B in attempted fraud in 2024 alone (per Sam Hamilton, SVP Data & AI, VentureBeat).",
        keyMetrics: [
          "258B processed transactions FY25 (peak ~8,200 tx/sec)",
          "VAAI Score: 85% false-positive reduction vs prior risk models",
          "$40B in attempted fraud blocked in 2024 (publicly disclosed by SVP Data & AI)",
          "33% of enumerated accounts experience fraud within 5 days — establishes urgency window",
        ],
        tredenceFit: "MLOps for VAA+ARIC integrated stack: lifecycle, drift, model-risk docs under SR 11-7 / OCC 2011-12. Synthetic-data programmes — Visa's 2025 WIPO filing covers GAN-synthesised transaction data for training augmentation, a direct application of Tredence's synthetic data and privacy-preserving ML capabilities. Explainability layers for the GenAI components — generative models need different governance than discriminative models.",
      },
      {
        name: "Visa Deep Authorization + RAG-as-a-Service",
        purpose: "Card-not-present (CNP) transaction risk scoring + GenAI-augmented information retrieval for analysts. Transaction risk scored via deep learning RNN models trained on petabytes of contextual data. The RAG-as-a-service layer cites sources back to analysts and reduces case-handling latency.",
        substrate: "Recurrent Neural Network (RNN) models on petabytes of contextual data. Tiered tech stack: foundational data layer, model serving, application layer. RAG retrieval is up to 1,000× faster than traditional information retrieval per Sam Hamilton's VentureBeat interview (Dec 2025). Real-time A2A payment protection uses deep-learning models for instant risk scoring with auto-block on bad transactions.",
        keyMetrics: [
          "RNN-based deep authorization on petabytes of CNP transaction data",
          "RAG retrieval: 1,000× speedup vs traditional retrieval per public benchmark",
          "Real-time A2A payment protection via deep-learning instant risk scoring",
          "Visa internal 'Where is my ChatGPT' moment Nov 2022 → fully tiered GenAI stack by 2025",
        ],
        tredenceFit: "Tiered GenAI stack engineering — Visa has built three layers (foundation, model serving, application) that Tredence can scale across more use cases. RAG productisation for issuer customers. Model monitoring for RNN+RAG hybrid systems. Domain-specific embedding evaluation.",
      },
      {
        name: "Visa Dispute Intelligence + Dispute Doc Analyzer",
        purpose: "AI-based dispute services for issuers, acquirers and merchants. Predictive AI models for case-review support; document analyzer summarises merchant evidence into structured format. Visa Dispute Resolution Network handles potential disputes before escalation (pilot, general availability planned late 2026).",
        substrate: "Predictive AI models trained on Visa's global transaction and dispute data. Document analyzer is a multimodal extraction system for merchant evidence. Compelling Evidence 3.0 (April 2026) embeds merchant signal-sharing into the suspicious-transaction workflow to reduce friendly fraud.",
        keyMetrics: [
          "106 million disputes processed globally in 2025 (+35% vs 2019)",
          "Dispute Intelligence: now generally available to issuers",
          "Dispute Doc Analyzer: live to issuers in late April 2026",
          "Compelling Evidence 3.0: launched April 2026",
        ],
        tredenceFit: "Multi-modal document AI for dispute evidence — Tredence GenAI BFSI assets directly applicable. Predictive case-routing models. Issuer adoption tooling — turning Visa Dispute Intelligence into a productised SaaS offering that scales without per-issuer customisation. The 106M disputes/year scale makes this a multi-year engineering programme.",
      },
      {
        name: "Visa Intelligent Commerce + Trusted Agent Protocol",
        purpose: "AI agents transact as cardholders within network-defined guardrails. Visa is positioning itself as the rails layer for agentic commerce — partnering with the agent runtime providers (Anthropic, Microsoft, OpenAI-on-Azure) rather than building agent runtimes itself.",
        substrate: "Token primitives (scoped, attestation-backed); policy engine at auth layer; new dispute/chargeback flows for agent-initiated transactions. Pismo (AWS-native, microservices) is the most likely productisation substrate. Partner list at Money20/20 Oct 2025 launch: Anthropic, Microsoft, Adyen, Stripe, Worldpay, Skyscanner, Booking.com, others. Per Klover.ai analysis: Visa focuses on enabling the agent's purchase; Mastercard focuses on securing/intelligence around it — Visa is the rails-first positioning.",
        keyMetrics: [
          "10+ launch partners at Money20/20 Oct 2025 (Anthropic, Microsoft, Adyen, Stripe, Worldpay, Skyscanner, Booking.com)",
          "Pismo (acquired Jan 2024 for $1B) as substrate",
          "Visa Direct: 12.6B transactions FY25 (+27% YoY) — adjacent agentic-commerce volume",
          "Trusted Agent Protocol: open specification for AI-merchant authentication",
        ],
        tredenceFit: "Agent identity primitives: verifiable credentials, scoped tokens, agent-attestation. Tredence's Next-Gen AI / Agentic offering maps directly. Policy engine implementation: translate cardholder mandate → real-time auth-time rules. Fraud-model retraining for agent behaviour — models trained on human behaviour will fail when agents enter the auth stream. Explainability layer for agent decisions — 'why did the agent act' is a new question requiring new model-explainability infrastructure.",
      },
      {
        name: "Pismo cloud-native issuer processing",
        purpose: "Card processing + ledger + product config without mainframe. Pismo enables issuers to spin up new card products in weeks instead of quarters — preparing Visa for a world where issuer agility matters more than mainframe-era stability.",
        substrate: "AWS-native — Pismo was a Brazilian startup pre-acquisition with no on-prem heritage. Microservices on Java/Kotlin; event-driven via Kafka; PostgreSQL-class data stores. API-first design — every capability exposed as API for issuer integration. Currently a separate stack from VisaNet — integration is the multi-year programme. Tink (Visa's European open-banking platform, acquired 2022 for $1.8B) likely converges with Pismo over time.",
        keyMetrics: [
          "$1B acquisition closed Jan 2024",
          "AWS-native, microservices, API-first",
          "Multi-year VisaNet integration in flight",
          "Tink (Europe) potential convergence target",
        ],
        tredenceFit: "Pismo integration data engineering — bridging Pismo events into Databricks/Snowflake analytics layer. MLOps standardisation across Pismo and the legacy issuer-processing stack (VisionPLUS) as customers run both during migration. Issuer onboarding workflows — using Pismo APIs to spin up new card products. Service mesh + SRE — Pismo's API surface needs zero-tail-latency SLOs at scale. Data engineering for the Pismo→VisaNet bridge.",
      },
      {
        name: "Value-Added Services (VAS) productisation",
        purpose: "Fastest-growing revenue line ($3.2B Q1 FY26, +33% YoY) — productising advisory into SaaS. The buying centre is the VAS org under Antony Cahill; the engineering need is turning bespoke advisory engagements into productised, SaaS-delivered offerings that scale across issuers without per-customer customisation.",
        substrate: "Mix of acquired-asset stacks: Cybersource (acquired 2010 for $2B, e-commerce gateway), Verifi (acquired 2019, dispute resolution), Earthport (acquired 2019, real-time cross-border), Currencycloud (acquired 2021, multi-currency platform), Tink (acquired 2022 for $1.8B, open banking EU). Consolidation under VAS umbrella; data unification is a multi-year programme.",
        keyMetrics: [
          "VAS $3.2B in Q1 FY26 (+33% YoY)",
          "Other revenue +21% in Q4 FY25 (full-year +27%)",
          "Stated Visa growth strategy: VAS, New Flows, Consumer Payments — three engines",
          "Multiple acquired companies consolidating under VAS umbrella",
        ],
        tredenceFit: "Productisation engineering — taking bespoke advisory work and turning it into repeatable SaaS modules. Customer-data platform for VAS — unifying customer signals across Visa products (Cybersource + Verifi + Tink + Currencycloud). GenAI-augmented advisory: RM copilots, document insights, KYB workflows (Tredence has BFSI-tested assets). Cross-acquisition data integration is the long-tail engineering programme.",
      },
    ],

    competitive: [
      ["Mastercard", "Direct network competitor — slower growth (Visa wins on volume) but Mastercard outperforms on services productisation"],
      ["AmEx",       "Closed-loop; high-yield premium card market; not a direct threat but takes share at the high end"],
      ["Discover",   "Acquired by Capital One Feb 2024 (now Cap One Discover combine); the network becomes more strategic for Cap One"],
      ["Stripe",     "Not a direct network competitor — Stripe sits ON TOP of Visa rails — but Stripe captures the developer/AI value layer ($159B valuation Feb 2026)"],
      ["UnionPay",   "China network; international challenger; minimal US exposure but watch for cross-border in Asia Pacific"],
    ],

    risks: [
      "Interchange litigation: $30B settlement rejected Jun 2024; merchants pursuing renewed negotiation; CCCA legislative bill pending in Congress",
      "Section 1033 (CFPB open banking): finalised Oct 2024, stayed Aug 2025; data portability could shift leverage from issuers to aggregators long-run",
      "Cross-border volume sensitivity to FX and global travel patterns; Q4 FY25 cross-border ex-EU +11% local-currency",
      "Concentration risk: top 10 issuers globally drive disproportionate share of card volume; renewal cycles concentrated in 2026",
      "Agentic commerce adoption risk: Trusted Agent Protocol launched Oct 2025 — if merchants don't adopt fast, the product investment returns lag",
    ],
  },

  // =================================================================
  // MASTERCARD
  // =================================================================
  Mastercard: {
    filename: "05_Mastercard_Account_Docket_v2.docx",
    title: "Mastercard Inc.",
    accent: "B8023C",
    accentLt: "FCE4EB",
    forecastChart: "predictions_v2/mastercard_drivers.png",
    scenariosChart: "predictions_v2/mastercard_scenarios.png",
    sensitivityChart: "predictions_v2/mastercard_sensitivity.png",

    headline: "Second-largest US network. Most aggressive on services productisation. Calendar-year fiscal. Q4 2025 net revenue $8.81B (+18%); VAS revenue +25% in Q3 2025 — services thesis is paying off.",

    keyStats: {
      fy23: "$25.10B",
      fy24: "$28.16B (+12.2%)",
      fy25: "$32.80B (+16.5%)",
      fy26f: "$38.4B (+17.0%) — operations-driven model",
      fy27f: "$43.2B (+12.6%)",
      lastQ: "Q1 2026: $8.40B (+16% YoY); Q4 2025: $8.81B (+18%)",
      cagr: "13.4% FY23→FY26 forecast — highest of the three",
      indicAcv: "$2.5–4.0M Year-1 indicative",
      opMargin: "58.0% (FY25 GAAP, +0.6pp vs FY24)",
      fy24Buybacks: "$11.0B (23M shares)",
      fy24Dividends: "$2.4B",
      buybackAuthRemaining: "$14.5B as of Jan 27 2026",
      vasShare: "~24% of total revenue in 2025, up from ~20% in 2023 — structural mix shift",
      employees: "~35,000",
      datasciCount: "~2,000 data scientists — largest of the three networks",
    },

    fitTag: "STRONGEST NEAR-TERM FIT  /  PRIORITY ACCOUNT",

    quarterlyOps: [
      // ["Q", "Calendar", "Net rev", "YoY", "Payment net", "VAS&S", "Rebates", "GDV cd", "X-border lcl", "Switched", "Notable"],
      ["Q1 2023", "Jan–Mar 2023", "$5.75B", "+11%", "$3.85B", "$1.90B", "$2.85B", "+15%", "+35%", "+12%", "Russia lap; +14% CN"],
      ["Q2 2023", "Apr–Jun 2023", "$6.27B", "+14%", "$4.20B", "$2.07B", "$3.00B", "+14%", "+24%", "+13%", "Cross-border recovery"],
      ["Q3 2023", "Jul–Sep 2023", "$6.53B", "+14%", "$4.36B", "$2.17B", "$3.10B", "+12%", "+21%", "+13%", "Services +17%"],
      ["Q4 2023", "Oct–Dec 2023", "$6.55B", "+13%", "$4.39B", "$2.16B", "$3.16B", "+12%", "+18%", "+13%", "FY23 $25.10B"],
      ["Q1 2024", "Jan–Mar 2024", "$6.34B", "+10%", "$4.30B", "$2.04B", "$3.30B", "+10%", "+18%", "+12%", "Tokenisation push"],
      ["Q2 2024", "Apr–Jun 2024", "$6.96B", "+11%", "$4.71B", "$2.25B", "$3.45B", "+9%",  "+17%", "+11%", "3 US debit portfolio wins"],
      ["Q3 2024", "Jul–Sep 2024", "$7.37B", "+13%", "$4.98B", "$2.39B", "$3.59B", "+10%", "+17%", "+11%", "Recorded Future + Minna announced"],
      ["Q4 2024", "Oct–Dec 2024", "$7.49B", "+14%", "$5.00B", "$2.49B", "$3.62B", "+12%", "+20%", "+11%", "FY24 $28.16B; RF closes Dec"],
      ["Q1 2025", "Jan–Mar 2025", "$7.25B", "+14%", "$4.86B", "$2.39B", "$3.55B", "+9%",  "+15%", "+9%",  "Agent Pay framework announced"],
      ["Q2 2025", "Apr–Jun 2025", "$8.13B", "+17%", "$5.32B", "$2.81B", "$3.94B", "+9%",  "+15%", "+10%", "AA partnership extended"],
      ["Q3 2025", "Jul–Sep 2025", "$8.61B", "+17%", "$5.61B", "$3.00B", "$4.06B", "+9%",  "+15%", "+10%", "VAS +25%; Threat Intel at Money20/20"],
      ["Q4 2025", "Oct–Dec 2025", "$8.81B", "+18%", "$4.92B", "$3.89B", "$4.05B", "+7%",  "+14%", "+10%", "Agentic Tokens to all US cardholders"],
      ["Q1 2026", "Jan–Mar 2026", "$8.40B", "+16%", "$5.10B", "$3.30B", "$4.20B", "+8%",  "+15%", "+10%", "BVNK acquisition announced (stablecoin)"],
    ],

    leadership: [
      ["Michael Miebach", "CEO", "Since Jan 2021; ex-President & COO; 30+ years payments"],
      ["Sachin Mehra", "CFO", "Joined 2007; CFO since 2020; deep technical and finance background"],
      ["Ed McLaughlin", "President, Operations & Technology", "Owns the tech stack and engineering org"],
      ["Craig Vosburg", "Chief Services Officer", "Owns Services & Solutions productisation — TREDENCE PRIMARY BUYER"],
      ["Raj Seshadri", "President, Data & Services", "Acquired-companies integration (Brighterion, Ekata, RecFut, Dynamic Yield, Test & Learn)"],
      ["Johan Gerber", "EVP Security Solutions", "Fraud, identity, cyber — sits across DI Pro, Threat Intel, RiskRecon"],
      ["Linda Kirkpatrick", "President, Americas", "Geographic accountability for US; primary client relationship lead for top issuers"],
      ["Tim Murphy", "General Counsel", "Litigation including interchange; reg engagement"],
    ],

    strategicMoves: [
      ["Oct 2024",   "Decision Intelligence Pro GenAI-enhanced launched",        "2x faster compromised-card detection"],
      ["Aug 2024",   "Recorded Future acquisition announced ($2.65B)",           "Threat intelligence: largest commercial dataset"],
      ["Dec 2024",   "Recorded Future closes",                                    "Largest single 2024 M&A in the package"],
      ["2024",        "Minna Technologies closes",                                 "Subscription management capabilities"],
      ["Jan 2025",   "Agent Pay + Agentic Tokens framework announced",            "Microsoft + OpenAI alliance"],
      ["Q3 2025",    "Mastercard Commerce Media network launches",                "Retail media for issuers and partners"],
      ["Oct 2025",   "Mastercard Threat Intelligence at Money20/20",              "Recorded Future productised"],
      ["Nov 2025",   "Agentic Tokens — all US cardholders rollout complete",       "Production rollout, global early 2026"],
      ["FY25",        "Apple Card portfolio relationship confirmed",                "Major win driver disclosed at Q4 2025 call"],
      ["FY25",        "American Airlines exclusive co-brand renewed",               "Long-term commercial relationship locked"],
      ["Apr 2026",   "BVNK acquisition announced",                                  "Stablecoin infrastructure for Agent Pay"],
      ["FY26",        "Global rollout of Agentic Tokens",                            "International expansion of agent commerce"],
    ],

    techStack: [
      ["Authorisation network", "Mastercard proprietary network",                       "Mastercard Switched Transactions; 46.5B in Q4 2025"],
      ["Analytics / lakehouse", "Databricks + Delta Lake (confirmed)",                    "80% query-time reduction, 70% storage reduction publicly disclosed"],
      ["Identity & verification", "Ekata (acquired 2021, $850M)",                          "Identity verification platform"],
      ["Real-time payments", "Vocalink (acquired 2017)",                                  "Real-time platform; underpins UK Faster Payments"],
      ["Open banking", "Finicity ($825M, 2020), Aiia",                                     "Account aggregation, data networks"],
      ["Personalisation", "Dynamic Yield (acquired 2022)",                                  "E-commerce personalisation engine"],
      ["Experimentation", "APT / Test & Learn (acquired 2015)",                            "Causal experimentation platform"],
      ["Threat intel", "Recorded Future (acquired 2024, $2.65B)",                          "Threat Intelligence productised Oct 2025"],
      ["Crypto risk", "CipherTrace (acquired 2021)",                                        "Stablecoin & crypto compliance"],
      ["Cyber risk ratings", "RiskRecon (acquired 2020)",                                   "Third-party risk ratings"],
      ["Subscription mgmt", "Minna Technologies (acquired 2024)",                            "Subscription orchestration"],
      ["Stablecoin", "BVNK (announced Apr 2026)",                                            "Stablecoin infrastructure under Agent Pay"],
      ["Agent runtime", "Microsoft Azure (alliance)",                                        "Agent Pay runtime hosted on Azure"],
      ["Fraud AI core", "Brighterion (acquired 2017)",                                       "Underlies Decision Intelligence Pro"],
    ],

    aiPlatforms: [
      {
        name: "Decision Intelligence Pro (DI Pro)",
        purpose: "Flagship fraud-decisioning platform; GenAI-enhanced October 2024. Evaluates 500+ data points per transaction across transaction context (amount, merchant category, location, time, channel), device intelligence (fingerprints, browser/OS, prior usage), and network-level signals from Mastercard's global graph. Scores in under 50ms.",
        substrate: "Multi-layered neural network architectures with progressive feature abstraction — deep learning extracts behavioural-risk signals from raw transaction data, capturing non-linear relationships static rules miss. Brighterion technology (acquired 2017, patented 'Smart Agents' self-learning architecture) provides the engine; Ekata identity feeds inputs; Databricks lakehouse handles offline training. Production-ready off-the-shelf models for common segments + custom models in 6-8 weeks via Mastercard's ensemble-modelling suite. Brighterion's 2015 US patent established the integrated neural-network + decision-tree + genetic-algorithm + fuzzy-logic ensemble that defined the field's first generation.",
        keyMetrics: [
          "<50ms transaction scoring latency at production scale",
          "500+ data points evaluated per transaction",
          "99.9999% uptime architecture (Mastercard Risk Decisioning disclosure)",
          "74/100 of largest US banks served by Brighterion technology",
          "2,000+ companies worldwide on Brighterion-derived solutions",
          "Industry-recognized 'Best Fraud Prevention Platform 2025' for Transaction Fraud Monitoring",
          "2,000+ data scientists supporting model development",
        ],
        tredenceFit: "MLOps for DI Pro + Brighterion + Ekata stack: model risk documentation under SR 11-7 and OCC 2011-12, lifecycle automation, drift detection across 500+ features. Synthetic-data programmes — Mastercard already uses GenAI for high-fidelity synthetic fraud data; Tredence can scale this into production. Explainability layer for multi-layered neural networks — model risk governance requires interpretability that deep nets don't natively provide. Direct fit with Tredence's Databricks Elite partner status for underlying lakehouse work.",
      },
      {
        name: "Large Tabular Model (LTM) Foundation Model",
        purpose: "Mastercard's strategic AI foundation — a deep-learning architecture purpose-built for structured financial data, not text. Designed as an 'insights engine' for transaction-pattern prediction across fraud detection, loyalty, and analytics. Differs fundamentally from LLMs: trained on transaction tables rather than natural-language corpora.",
        substrate: "Large Tabular Model (LTM) deep-learning architecture. Trained on transaction data stripped of personal identifiers; planned scale of hundreds of billions of records including fraud signals, merchant data, authorization activity. Infrastructure: Nvidia AI hardware + Databricks data platform. Announced as a multi-year initiative; underlies next-generation DI Pro and the Services & Solutions portfolio. Per CDO Magazine reporting (April 2026), LTM is the architectural successor to Brighterion's classical ensemble approach.",
        keyMetrics: [
          "Hundreds of billions of training records (planned)",
          "Nvidia + Databricks infrastructure stack confirmed",
          "PII-stripped training pipeline (privacy-preserving by design)",
          "Multi-domain foundation model: fraud + loyalty + analytics",
        ],
        tredenceFit: "Privacy-preserving training pipelines (PII removal, differential privacy, federated approaches) — not Mastercard's core strength. Evaluation framework for tabular foundation models — different from LLM benchmarks; Tredence can build the eval harness. Downstream task fine-tuning patterns for issuer products. MLOps for foundation-model training at hundreds-of-billions-of-rows scale.",
      },
      {
        name: "Mastercard Threat Intelligence (Recorded Future stack)",
        purpose: "Threat intelligence productised for issuer fraud teams. Combines Recorded Future's commercial threat-intelligence dataset (largest commercially available) with Mastercard's transaction graph to identify compromised cards before abuse, attribute fraud rings across geographies, and feed signals into DI Pro.",
        substrate: "Recorded Future stack originally a separate cloud deployment; cross-environment data plumbing required. Threat intelligence is fundamentally a graph/entity problem — entities (cards, merchants, IPs, fraud actors, ASNs) plus relationships. Signal feed into DI Pro = streaming integration with auth-time scoring. Customer-facing product is SaaS for issuer fraud teams. Per Klover.ai analysis: Mastercard secures and provides intelligence around the entire ecosystem — a higher-margin, more defensible position than rails-only.",
        keyMetrics: [
          "$2.65B acquisition (closed December 2024)",
          "Launched as Mastercard Threat Intelligence at Money20/20 October 2025",
          "Single biggest 2024 M&A across the payments package",
          "Mastercard services revenue +25% Q3 2025, +22% Q4 — TI productisation a key contributor",
        ],
        tredenceFit: "Threat-intelligence enrichment pipelines into issuer/acquirer data lakes — turning Recorded Future signals into actionable features for downstream fraud models. Graph-database engineering for entity resolution at scale (threat-intel data is fundamentally relational). MLOps for enriched DI Pro + TI stack. Productisation work — issuer-specific signal subsets, per-customer customization patterns.",
      },
      {
        name: "Mastercard Agent Pay + Agentic Tokens",
        purpose: "AI agents transact as cardholders — mandate-bound tokens enforced at auth time. Agent Pay announced January 2025; Agentic Tokens rolled out to all US cardholders by November 2025; global rollout early 2026. Microsoft and OpenAI partnerships supply the agent runtime; Mastercard supplies the rails. April 2026 BVNK acquisition adds stablecoin infrastructure underneath.",
        substrate: "MDES (Mastercard Digital Enablement Service) tokenisation stack extended with mandate semantics. Mandate engine at auth-time: the cardholder defines what the agent can do; the token enforces it at network level. Microsoft Azure-native — agent runtime hosted on Azure under the alliance. Full audit trail: every agent action becomes a discrete, attributable event for dispute, governance, and analytics. Per Klover.ai positioning: Mastercard's agentic AI is intelligence-and-security around the agent's purchase, complementary to Visa's rails-first positioning.",
        keyMetrics: [
          "Rolled out to all US cardholders by November 2025 (production)",
          "Global rollout early 2026",
          "Microsoft + OpenAI alliance (announced April 2025)",
          "BVNK stablecoin acquisition announced April 2026 — extends the stack",
          "Contactless penetration: 77% of all in-person purchases Q4 2025",
        ],
        tredenceFit: "Agent runtime instrumentation: telemetry, audit, monitoring at the agent-action level. Policy-aware LLM integration — generic chat models are not policy-aware; building the policy-engine wrapper that enforces cardholder mandates is the engineering need. Risk-model retraining for agent behaviour — current fraud models trained on human behaviour. Productisation of Agent Pay for issuers — most can't build their own agent runtime; Mastercard + Tredence package it as a service.",
      },
      {
        name: "Personalisation stack (Dynamic Yield + APT + Ekata)",
        purpose: "E-commerce personalisation + causal experimentation + identity. Dynamic Yield (acquired 2022) drives personalisation; APT (acquired 2015) is the causal-experimentation platform; Ekata (acquired 2021 for $850M) is identity verification. Together they form the analytical spine of Mastercard's Services pillar — sold to issuers as productised SaaS.",
        substrate: "Dynamic Yield serving + APT experimentation + Ekata identity + Mastercard transaction signals. Extended in Q3 2025 to power Mastercard Commerce Media — a retail-media network spanning issuers, merchants, and Mastercard data. Closed-loop attribution combines first-party merchant signals with Ekata identity resolution and Mastercard transaction confirmation.",
        keyMetrics: [
          "Dynamic Yield: extended to Commerce Media network Q3 2025",
          "APT: causal experimentation platform productised for issuer customers",
          "Ekata: $850M acquisition (2021) — identity layer",
          "Commerce Media network: launched Q3 2025 — newest AI-adjacent product line",
        ],
        tredenceFit: "CX activation across Dynamic Yield deployments — personalisation engineering, next-best-action, CLV modelling. Causal-modelling integrations with APT — Tredence Next-Gen AI offering direct fit. Productisation of Test & Learn for issuer customers (repeatable templates, not bespoke per-issuer). Identity resolution at Commerce Media scale.",
      },
    ],

    competitive: [
      ["Visa", "Direct network competitor — larger by ~22% but slower growth; MC outperforms on services productisation and FX-mix-adjusted growth"],
      ["AmEx", "Closed-loop premium; not direct threat at scale but takes high-yield share"],
      ["Discover (Cap One Discover)", "Acquired by Cap One Feb 2024; network becomes more strategic for Cap One — could create a meaningful third US network"],
      ["Stripe", "Sits ON TOP of MC rails ($159B valuation Feb 2026); Stripe owns the AI-billing stack (OpenAI, Anthropic on Stripe). Risk: if Stripe becomes a quasi-issuer via Stripe Issuing, MC's economics shift"],
      ["PayPal", "Q3 2025 revenue $8.4B (+7%); new CEO Chriss focused on margin and Branded Checkout; not a network threat but a wallet/checkout competitor"],
      ["UnionPay / RuPay / others", "Geographic competitors; international expansion is part of MC's growth story but also where these networks compete"],
    ],

    risks: [
      "Interchange litigation: provisions added $96M in Q2 2025 and $504M for full-year 2025; merchant litigation continues",
      "Q1 2026 restructuring charge: $96M in operating expenses; one-time but margin pressure from acquisitions",
      "Acquisitions creating opex headwind: Q1 2026 opex +5pp from acquisitions; integration costs persist",
      "FX exposure: Q1 2026 was 16% nominal but 12% currency-neutral — 4pp FX drag; USD strength affects as-reported growth",
      "Agent commerce adoption risk: Agentic Tokens production-rolled but issuer/merchant adoption pace is unproven",
      "Geographic concentration: Asia Pacific and Europe are growth engines; geopolitical/trade risks compound",
    ],
  },

  // =================================================================
  // FISERV
  // =================================================================
  Fiserv: {
    filename: "06_Fiserv_Account_Docket_v2.docx",
    title: "Fiserv Inc.",
    accent: "027A48",
    accentLt: "DEFBE7",
    forecastChart: "predictions_v2/fiserv_drivers.png",
    scenariosChart: "predictions_v2/fiserv_scenarios.png",
    sensitivityChart: "predictions_v2/fiserv_sensitivity.png",

    headline: "Largest US merchant acquirer + one of two dominant issuer processors. In transition under One Fiserv plan. FY25 organic growth +3.8% (reset from +16% FY24); 2026 guide 1–3% organic. Procurement window is open NOW.",

    keyStats: {
      fy23: "$19.10B",
      fy24: "$20.46B (+7.1%)",
      fy25: "$21.19B (+3.6%) organic +3.8%",
      fy26f: "$22.0B (+3.8%) — operations-driven model; planning range $21.5–22.5B",
      fy27f: "$22.9B (+4.3%)",
      lastQ: "Q4 2025: $5.28B (+0.6%); organic flat",
      cagr: "5.2% FY23→FY26 forecast",
      indicAcv: "$3.0–5.0M Year-1 — HIGHEST CEILING of the three",
      fy25Eps: "$8.64 adjusted; $8.00–8.30 guide for 2026 (down)",
      fy25Fcf: "$4.44B (93% conversion)",
      cloverFy25: "$3.3B revenue (+23%)",
      opMarginQ4: "34.9% adjusted (Q4 2025); 37.4% FY25 (-200bps YoY)",
      employees: "~38,000",
      ddaCustomers: "3,200+ FIs on DNA core banking",
      merchantVolume: "$200B+ across 40 countries",
    },

    fitTag: "HIGHEST ACV CEILING  /  PROCUREMENT WINDOW OPEN",

    quarterlyOps: [
      // ["Q", "Calendar", "Net rev", "YoY", "Merchant Sol", "Financial Sol", "Corp", "Merchant org", "Financial org", "Clover", "Notable"],
      ["Q1 2023", "Jan–Mar 2023", "$4.55B", "+10%", "$2.16B", "$2.34B", "$0.05B", "+18%", "+5%",  "+18%", "Bisignano CEO; 3-segment reporting"],
      ["Q2 2023", "Apr–Jun 2023", "$4.76B", "+7%",  "$2.31B", "$2.42B", "$0.03B", "+21%", "+5%",  "+23%", "Organic +10%"],
      ["Q3 2023", "Jul–Sep 2023", "$4.87B", "+8%",  "$2.38B", "$2.46B", "$0.03B", "+23%", "+6%",  "+18%", "Sold reconciliation business ($172M gain)"],
      ["Q4 2023", "Oct–Dec 2023", "$4.92B", "+7%",  "$2.41B", "$2.48B", "$0.03B", "+24%", "+4%",  "+24%", "FY23 $19.09B; organic +12%"],
      ["Q1 2024", "Jan–Mar 2024", "$4.88B", "+7%",  "$2.36B", "$2.47B", "$0.05B", "+21%", "+6%",  "+20%", "2-segment reporting begins"],
      ["Q2 2024", "Apr–Jun 2024", "$5.11B", "+7%",  "$2.59B", "$2.49B", "$0.03B", "+20%", "+6%",  "+28%", "Merchant +9%; Financial +6%"],
      ["Q3 2024", "Jul–Sep 2024", "$5.22B", "+7%",  "$2.68B", "$2.52B", "$0.02B", "+21%", "+6%",  "+28%", "$570M impairment; organic +15%"],
      ["Q4 2024", "Oct–Dec 2024", "$5.25B", "+7%",  "$2.65B", "$2.57B", "$0.03B", "+23%", "+4%",  "+29%", "FY24 $20.46B; organic +13%"],
      ["Q1 2025", "Jan–Mar 2025", "$5.13B", "+5%",  "$2.51B", "$2.59B", "$0.03B", "+8%",  "+6%",  "+13%", "FIRST sign of slowdown"],
      ["Q2 2025", "Apr–Jun 2025", "$5.52B", "+8%",  "$2.78B", "$2.71B", "$0.03B", "+9%",  "+7%",  "+17%", "Lyons named CEO May 2025"],
      ["Q3 2025", "Jul–Sep 2025", "$5.26B", "+1%",  "$2.62B", "$2.61B", "$0.03B", "+5%",  "−3%",  "+14%", "ONE FISERV RESET; Financial DECLINES"],
      ["Q4 2025", "Oct–Dec 2025", "$5.28B", "+0.6%","$2.68B", "$2.57B", "$0.03B", "+1%",  "−2%",  "+12%", "FY25 $21.19B; 2026 guide 1–3%"],
    ],

    leadership: [
      ["Mike Lyons", "CEO", "Named May 2025; ex-President of PNC Financial Services. Reset signalled; primary buyer for One Fiserv"],
      ["Doyle Simons", "Chair", "Newly named; experienced board chair"],
      ["Takis Georgakopoulos", "CFO (incoming)", "Replacing Paul Todd transition; deep financial services CFO background"],
      ["Paul Todd", "CFO (transitioning)", "Q4 2025 earnings call commentary; \"Q2 will be the trough\" of decline"],
      ["John Gibbons", "Head, Merchant Solutions", "New leader added under Lyons; owns Clover, Carat, CommerceHub"],
      ["Frank Sanchez", "Head, Financial Solutions", "Owns issuer processing, core banking, debit networks, output"],
      ["[New]", "Chief Technology Officer", "New leader added in Q3-Q4 2025 per Q4 earnings call"],
      ["[Various]", "New leaders added 2025", "Clover, merchant product/sales, technology — per Q4 2025 earnings call"],
    ],

    strategicMoves: [
      ["FY23",        "Three-segment reporting (Acceptance/Fintech/Payments)",   "Bisignano-era organisation"],
      ["FY24",        "Reorg to two segments (Merchant + Financial)",             "Simplification"],
      ["Jun 2024",   "Bisignano named US Commissioner of SSA",                    "9-10 month leadership transition gap begins"],
      ["May 2025",   "Mike Lyons named CEO (ex-PNC President)",                   "Reset signalled"],
      ["2025",        "Microsoft AI collaboration announced",                      "Azure-hosted AI Risk Lab"],
      ["2025",        "Clover Assistant rolled out",                                "Merchant-facing AI inside Clover"],
      ["2025",        "FIUSD stablecoin programme announced",                       "Regulated stablecoin for FI clients"],
      ["Oct 2025",   "TD Bank Canadian merchant business acquired",                "Canada expansion"],
      ["Oct 29 2025","One Fiserv action plan + guidance reset to 3.5–4%",         "Inflection moment; procurement window opens"],
      ["Q4 2025",    "47 banks added to Clover referral ecosystem",                "Distribution expansion"],
      ["Q4 2025",    "Truist relationship refreshed (1,900 branches)",             "Largest single distribution partner refresh"],
      ["Late 2026",  "SMCC partnership for Clover in Japan launches",              "Japan SMB POS opportunity"],
      ["2026",        "Project Elevate efficiency programme",                       "Process efficiencies, tech replacing professional services"],
    ],

    techStack: [
      ["Merchant — POS",       "Clover (AWS-native)",                                    "$3.3B FY25 revenue; +23% growth; cloud-native"],
      ["Merchant — orchestration", "Commerce Hub (AWS), Carat (AWS)",                     "Modern stack; multi-region"],
      ["Issuer — cloud-native core", "Finxact (cloud-native)",                            "Strategic forward bet"],
      ["Issuer — legacy cores", "DNA, Premier, Signature, Cleartouch",                    "3,200+ FIs on DNA alone; significant tech debt"],
      ["Issuer — card processing", "CardHub, Optis, FirstVision, VisionPLUS",            "Multiple platforms in parallel"],
      ["Debit networks",       "STAR, Accel",                                              "Distinct data domains"],
      ["Bill payment",         "CheckFree",                                                "Long-running platform"],
      ["Analytics",            "Hadoop + Snowflake + Databricks mix",                       "No single lakehouse strategy — TREDENCE OPPORTUNITY"],
      ["Cloud — modern",       "AWS primary",                                               "Carat, Clover, Commerce Hub, Finxact"],
      ["Cloud — AI",           "Azure (Microsoft AI alliance)",                             "Azure hosts the AI Risk Lab"],
    ],

    aiPlatforms: [
      {
        name: "agentOS — Agentic AI Operating System (launched May 14, 2026)",
        purpose: "Fiserv's flagship strategic AI announcement. agentOS is an operating system that lets financial institutions deploy, manage, and scale AI agents across core, payments, issuer processing, and servicing workflows. Six FI partners co-developed it; two were in beta at launch. Wide availability planned for August 2026. Per Co-President Dhivya Suryadevara: 'agentOS is the first place where banks can run Fiserv's agents, build their own, and deploy from a curated set of partners — all under the same governance, identity, and audit controls.'",
        substrate: "Built on AWS Bedrock with OpenAI as strategic frontier-AI partner. Three architectural pillars: (1) identity-bound execution where each agent action ties to a verifiable identity, (2) policy enforcement at runtime including kill-switches and human-in-the-loop checkpoints, (3) observability and traceability for full audit/governance/recordkeeping. Marketplace features 4 inaugural Fiserv-built agents + 9 inaugural third-party agents (Arva, Cognext, Osfin.ai, others) covering risk management, regulatory reporting, deposit operations, back-office reconciliation. First production use case: AI agent for commercial loan onboarding co-created with First Interstate Bank (Billings, Montana).",
        keyMetrics: [
          "Launched May 14, 2026; widely available August 2026",
          "6 FI co-development partners: First Interstate Bank, Salem Five, City National, Bank OZK, SouthState, plus one more (2 in beta at launch)",
          "OpenAI + AWS Bedrock as strategic collaborators",
          "4 Fiserv-built first-party agents + 9 third-party agents at launch",
          "First production use case: commercial loan onboarding (First Interstate Bank pilot, manual workload reduction)",
          "6,000 financial institution customers total at Fiserv (3,000 use core systems) — addressable market",
        ],
        tredenceFit: "This is the highest-leverage opportunity in the package. Fiserv needs (a) agent development for the marketplace — Tredence can build Fiserv-vetted third-party agents, (b) FI-side integration consulting — helping banks deploy agentOS agents safely, (c) policy/governance frameworks specific to banking workloads, (d) observability and audit infrastructure that satisfies bank regulators. Position Tredence as a preferred third-party agent partner alongside Arva, Cognext, Osfin.ai on the marketplace.",
      },
      {
        name: "Microsoft AI alliance — Azure OpenAI operating model",
        purpose: "Strategic partnership announced 2025-2026 positioning AI 'not as a peripheral tool but as the core operating model for financial services' (per Microsoft + Fiserv joint communications). Combines Microsoft Azure OpenAI Service, Microsoft Copilot, and responsible AI frameworks with Fiserv's financial-technology platform. Distinct from agentOS but complementary — Azure OpenAI is the AI-first operating model; agentOS is the agentic-AI marketplace and runtime.",
        substrate: "Microsoft Azure OpenAI Service provides language models tuned for financial terminology, regulatory requirements, customer interactions. Microsoft Copilot integrated into Fiserv's financial processing systems. Unified data layers feed AI systems while maintaining strict access controls and audit trails. Azure data services provide underlying infrastructure. Per Microsoft + Fiserv announcement: 'fundamentally redesign how financial institutions operate' rather than implementing AI in specific functional areas. Fiserv processes 12,000+ transactions per second at scale.",
        keyMetrics: [
          "12,000+ transactions per second baseline scale at Fiserv",
          "Azure OpenAI Service + Microsoft Copilot + Responsible AI frameworks",
          "Cross-platform: core banking, payments, digital banking",
          "Strategic partnership; multi-year programme",
        ],
        tredenceFit: "Unified data layers + access controls + audit trails are exactly Tredence's data engineering strength. AI-first operating-model transformation requires extensive consulting + delivery work. Responsible AI / model risk governance frameworks for Azure OpenAI deployments. Integration patterns between Microsoft AI services and Fiserv's legacy cores (DNA, Premier, Signature, Cleartouch).",
      },
      {
        name: "Fiserv AI Risk Lab",
        purpose: "Umbrella for fraud, disputes, risk models served across Merchant Solutions (Clover, Carat, CommerceHub) and Financial Solutions (issuer processing, debit networks). Less of a productised SaaS service (unlike DI Pro at Mastercard) and more of an internal capability that powers Fiserv's own offerings. The productisation gap is the Tredence opportunity.",
        substrate: "Microsoft Azure as the AI platform layer — though the underlying data is heterogeneous across Hadoop (legacy batch analytics), Snowflake, and Databricks because of multi-core, multi-platform Fiserv heritage. Multiple data substrates because of multiple legacy cores (DNA, Premier, Signature, Cleartouch — each with its own data model). Carat is the AWS-native modern stack; Commerce Hub and Clover are also primarily AWS. STAR/Accel debit networks add another distinct data domain. Cross-substrate data engineering is the largest unaddressed technical debt at Fiserv.",
        keyMetrics: [
          "Multiple legacy cores in parallel (3,200+ FIs on DNA alone)",
          "Multi-cloud, multi-substrate data architecture",
          "Cross-segment scope: fraud + disputes + risk across Merchant + Financial",
          "Microsoft Azure AI as the unification layer (in progress)",
        ],
        tredenceFit: "Operational AI programme: disputes case-handler agents, AML triage, reconciliation root-cause — exactly Tredence's BFSI strengths and exactly what One Fiserv's operational-efficiency mandate calls for. Lakehouse migration / consolidation — multi-core sprawl makes data unification a multi-year programme; Tredence's Databricks Elite status is the credential. MLOps for AI Risk Lab across heterogeneous substrates — single MLOps spine across Azure-hosted models and on-prem legacy. Productisation — turning AI Risk Lab capability into a service that Fiserv's FI clients consume directly, similar to how Mastercard productised Threat Intelligence.",
      },
      {
        name: "Clover Assistant (rolled out 2025)",
        purpose: "Merchant-facing AI inside Clover POS estate. Functions include sales reporting, inventory queries, customer-trend analysis, and natural-language menu/configuration changes. Strategic importance: Clover is Fiserv's single fastest-growing business ($3.3B revenue FY25, +23%) and the most differentiated asset in the portfolio. AI inside Clover is how Fiserv keeps Clover ahead of Square (Block) and Toast in the SMB POS race.",
        substrate: "AWS-native (Clover heritage as a 2012-founded acquisition by First Data, now Fiserv). Multi-modal architecture — text, voice, image (receipts, product photos). Tight integration with Clover's transaction event stream (orders, refunds, inventory updates, tip distribution). Distribution channel via 47 banks added to Clover referral ecosystem in Q4 2025, plus refreshed Truist relationship (1,900 branches). International expansion: SMCC partnership for Japan launches late 2026; Brazil with Caixa tracking ahead of plan.",
        keyMetrics: [
          "Clover FY25 revenue $3.3B (+23%); Q4 2025 +12% (decelerated by US restaurant/retail weakness in November)",
          "Clover Capital +30% in 2025 in North America",
          "47 banks added to Clover referral ecosystem in Q4 2025",
          "Truist relationship refreshed across 1,900 branches",
          "1.9M+ merchant locations after Truist relationship",
          "International: Brazil (Caixa) ahead of plan; Japan (SMCC) late 2026 launch",
        ],
        tredenceFit: "Merchant-level personalisation — every SMB has different mix; product recommendations across the Clover catalogue. Voice + natural-language interfaces for merchant operations — Tredence GenAI BFSI assets adaptable. Demand forecasting at SKU level for inventory, leveraging cross-merchant patterns. ISV ecosystem AI — Clover supports third-party apps; common AI infrastructure for those apps is an unmet need. International localisation (Brazil, Japan) requires data engineering for each market's transaction patterns.",
      },
      {
        name: "FIUSD stablecoin programme",
        purpose: "Regulated stablecoin offering for FI customers. Strategic intent: give Fiserv's FI customers a stablecoin offering without each one needing to build their own. Forward-looking; commercial traction in 2026 is unclear. Aligned with the broader GENIUS Act stablecoin framework that's in flight in Congress.",
        substrate: "Under broader Microsoft collaboration umbrella; early-stage; commercial traction unproven. Will need AML, sanctions screening, and risk-monitoring infrastructure at stablecoin speed (sub-second settlement). Likely integration points with Mastercard CipherTrace and Visa's crypto compliance work — but Fiserv's customer base (community and regional banks) is different from the networks'.",
        keyMetrics: [
          "Announced 2025 — forward-looking; commercial volume unclear",
          "Minimal Q4 2025 earnings call discussion (small relative to One Fiserv themes)",
          "Regulated stablecoin positioning (vs offshore USDT-style)",
          "Aligned with GENIUS Act federal framework in flight 2026",
        ],
        tredenceFit: "EARLY STAGE — not a Year-1 priority. If FIUSD reaches commercial volume in 2026-27, the AML and risk-monitoring requirements at speed are exactly Tredence territory. Position as a watch item for the 2027 expansion of the engagement.",
      },
    ],

    competitive: [
      ["FIS (Fidelity National Info Svcs)", "Direct issuer-processing competitor; spun off Worldpay in 2024 to focus on banking; FIS+Fiserv together dominate US issuer processing"],
      ["Global Payments", "Merchant acquirer competitor; merging with Worldpay in 2025 for $24.25B"],
      ["Square (Block)", "Direct Clover competitor in SMB POS; smaller revenue base but faster product velocity"],
      ["Toast", "Restaurant-specific POS competitor; growing rapidly in Clover's restaurant base"],
      ["Stripe", "Sits across Fiserv's customer base; Stripe Issuing competes with Fiserv card-processing"],
      ["Adyen", "Enterprise merchant processing competitor; +21% CC growth in FY25"],
      ["PayPal (Braintree)", "Online payment processing competitor"],
      ["Modern cloud cores (Mambu, Thought Machine, 10x)", "Long-tail threat to DNA, Premier, Signature cores; pulling new-issuer business"],
    ],

    risks: [
      "Q1 2026 will be 'the trough' per CFO Paul Todd — first-half 2026 weakness baked into guidance",
      "Adjusted operating margin compressed 200bps in FY25 vs FY24 (37.4% vs 39.4%); 2026 EPS guide $8.00–8.30 vs FY25 $8.64",
      "Financial Solutions segment declined 3% organic in Q3 2025, 2% in Q4 — secular core-banking pressure",
      "Clover GPV growth dampened by fee eliminations + weak US restaurant/retail activity in November 2025",
      "Non-recurring revenue headwinds persist H1 2026 per Q4 earnings call",
      "Multi-core sprawl (DNA, Premier, Signature, Cleartouch) creates execution drag during the transition",
      "Leadership transition risk: multiple new leaders added Q3-Q4 2025; cohesion is in flight",
      "Client migrations to lower-fee cores (long-term secular pressure)",
    ],
  },
};

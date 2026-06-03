# Tredence — US Payments Coverage Package

This repository contains everything needed to generate, regenerate, and maintain the Tredence US Payments coverage package for Visa, Mastercard, and Fiserv.

## Quick start (5 minutes)

1. **Open this folder in VS Code** (`File → Open Folder…`)
2. **Install dependencies** — open VS Code terminal (Ctrl+`) and run:
   ```bash
   pip install -r requirements.txt
   npm install
   ```
3. **Rebuild everything** — press `Ctrl+Shift+B` (or `Cmd+Shift+B` on Mac), choose "Rebuild all deliverables"
4. **Open the dashboard** — double-click `outputs/07_Payments_Coverage_Dashboard.html`

That's it. The whole package regenerates in ~30 seconds.

---

## Folder structure

```
tredence-payments-coverage/                ← you are here
│
├── README.md                              ← this file
├── EMAILS.md                              ← two ready-to-send drafts (internal + external)
├── requirements.txt                       ← Python dependencies
├── package.json                           ← Node.js dependencies
├── .gitignore                             ← excludes outputs/ from version control
│
├── .vscode/
│   ├── settings.json                      ← editor preferences
│   └── tasks.json                         ← one-key build (Ctrl+Shift+B)
│
├── (source code at root for compatibility)
├── prediction_model_v2.py                 ← OPERATIONS-DRIVEN forecast model
├── account_scorer.py                      ← regenerates Account_Scoring_Matrix.xlsx
├── docket_v2_data.js                      ← centralised company data library
├── build_briefing_memo.js                 ← builds the briefing memo
├── build_us_payments_research_v2.js       ← builds the deep research document
├── build_payments_deck.js                 ← builds the AI engineering deck (client-shareable)
├── build_dockets_v2.js                    ← builds all three account dockets
├── build_deep_research_lib.js             ← shared helper library
├── dashboard_template.html                ← source for the interactive dashboard
├── operational_forecasts.json             ← consumed by the builders
│
├── outputs/                               ← final deliverables (regeneratable)
│   ├── 01_Payments_Coverage_Briefing_Memo.docx
│   ├── 02_US_Payments_Deep_Research_v2.docx
│   ├── 03_US_Payments_AI_Engineering_Deck.pptx       ← CLIENT-SHAREABLE
│   ├── 04_Visa_Account_Docket_v2.docx
│   ├── 05_Mastercard_Account_Docket_v2.docx
│   ├── 06_Fiserv_Account_Docket_v2.docx
│   ├── 07_Payments_Coverage_Dashboard.html
│   └── 08_Account_Scoring_Matrix.xlsx
│
├── predictions_v2/                        ← chart PNGs from prediction_model_v2.py
│   ├── visa_drivers.png         visa_scenarios.png         visa_sensitivity.png
│   ├── mastercard_drivers.png   mastercard_scenarios.png   mastercard_sensitivity.png
│   ├── fiserv_drivers.png       fiserv_scenarios.png       fiserv_sensitivity.png
│   └── operational_forecasts.json
│
└── _archive/                              ← empty by default; put deprecated files here
```

---

## Run sequence

When a new quarter's earnings drop:

### Step 1 — Update the data
Open `prediction_model_v2.py`. Find the dictionaries near the top:
- `VISA_DRIVERS["rows"]` — add a row for the new Visa quarter
- `MASTERCARD_DRIVERS["rows"]` — add a row for the new Mastercard quarter
- `FISERV_DRIVERS["rows"]` — add a row for the new Fiserv quarter

Each row needs the operational drivers (revenue lines, growth percentages, notable event). Use the existing rows as templates.

### Step 2 — Sync the data file
Open `docket_v2_data.js`. In the `quarterlyOps` array for each company, add the same new quarter. The two files stay in sync manually — the prediction model needs raw numbers; the docket needs human-readable narrative.

### Step 3 — Rebuild
Press `Ctrl+Shift+B` in VS Code (default task: "Rebuild all deliverables"), or from the terminal:
```bash
npm run build
```
or step by step:
```bash
python3 prediction_model_v2.py
python3 account_scorer.py
node build_briefing_memo.js
node build_us_payments_research_v2.js
node build_dockets_v2.js
node build_payments_deck.js
```

### Step 4 — Verify
Open `outputs/07_Payments_Coverage_Dashboard.html` in any browser. The new quarter should appear in the relevant company tab.

---

## VS Code tasks (Ctrl+Shift+P → "Tasks: Run Task")

| Task | What it does |
|---|---|
| **Rebuild all deliverables** | Full regeneration (Ctrl+Shift+B default) |
| Forecast only (Python) | Run prediction_model_v2.py |
| Account scoring only | Run account_scorer.py |
| Briefing memo only | Build just the briefing memo |
| Deep research only | Build just the research doc |
| Dockets only | Build just the three dockets |
| Deck only | Build just the deck |
| Open dashboard in browser | Launch the dashboard locally |

---

## Data lineage

```
SEC EDGAR (8-K, 10-Q, 10-K)
    ↓
prediction_model_v2.py  *_DRIVERS arrays
    ↓
python3 prediction_model_v2.py
    ├──► predictions_v2/*.png (9 charts)
    └──► operational_forecasts.json
            ↓
docket_v2_data.js  quarterlyOps + AI platforms
    ↓
node build_*.js
    └──► outputs/*.docx + *.pptx + *.html + *.xlsx
```

---

## Distribution rules — who gets what

| File | Audience |
|---|---|
| **03_US_Payments_AI_Engineering_Deck.pptx** | **CLIENT-SHAREABLE** — safe to send externally |
| All other outputs | Internal Tredence only |
| Source code (.py, .js) | Internal only |

When sending the deck externally, use **EMAIL 2** in `EMAILS.md`. Do not send any other file externally.

---

## Files you can safely delete from old folder

If your previous folder has these leftover files from earlier iterations:

- `prediction_model.py` — v1 time-series model (superseded by v2)
- `predictions/` folder — v1 chart PNGs (superseded by predictions_v2/)
- `build_enhanced_dockets.js`, `build_visa_docket.js`, `build_mastercard_docket.js`, `build_fiserv_docket.js` — replaced by `build_dockets_v2.js`
- `build_deep_research_p1.js`, `build_deep_research_p2.js` — replaced by `build_us_payments_research_v2.js`
- Any `*.pdf`, `*.jpg`, `dash_*.png` at root — QA previews

Or move them to `_archive/` if you want to keep them for reference.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError: No module named 'pandas'` | `pip install -r requirements.txt` |
| `Cannot find module 'docx'` | `npm install` |
| Dashboard tab clicks don't work | Try Chrome/Edge/Firefox; press F12 → Console |
| Chart images missing from dockets | Run `python3 prediction_model_v2.py` first |

---

## Forecast methodology (one paragraph)

The forecast is operations-driven, not autoregressive. For each company, revenue is decomposed into the operational lines actually reported:

- **Visa**: `service_rev + data_proc + intl_trans + other_rev − client_incentives`
- **Mastercard**: `payment_network_rev + vas_solutions_rev` (rebates netted in disclosure)
- **Fiserv**: `merchant_sol_rev + financial_sol_rev + corporate`

Each line is forecast separately using damped growth toward a long-run rate calibrated from management guidance. Net revenue is then recomposed. Full methodology is documented inline in `prediction_model_v2.py`.

---

Built by Tredence AI Engineering · Internal use · Pursuit-readiness, not a commercial deal sheet

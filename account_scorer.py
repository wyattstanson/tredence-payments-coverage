"""
Tredence Account Intelligence — Pursuit Prioritisation Scorer
=============================================================

A small, opinionated scoring tool that compares Visa, Mastercard and Fiserv
on a structured rubric and emits (a) a ranked table to stdout and (b) an
Excel workbook with the scores, weights, and rank-by-workstream breakdown.

The rubric encodes the analytical content of the three account dockets so
that pursuit-prioritisation conversations are anchored on the same numbers.

Usage:
    python account_scorer.py                # prints results, writes xlsx
    python account_scorer.py --no-xlsx      # console only
"""

from __future__ import annotations

import argparse
import os
import sys
from dataclasses import dataclass, field
from typing import Dict, List, Tuple


# --------------------------------------------------------------------------
# Rubric — what we score on, and how much each dimension matters.
# Weights sum to 1.0. Each score is on a 1–5 scale.
# Sources for each score are in the corresponding account docket; this file
# is the executable summary of those judgments.
# --------------------------------------------------------------------------

WEIGHTS: Dict[str, float] = {
    "near_term_demand":         0.20,   # Is the buyer actively spending now?
    "capability_fit":           0.20,   # Tredence services × account workload
    "tech_stack_alignment":     0.10,   # Databricks / Azure / AWS overlap
    "displacement_difficulty":  0.15,   # Inverse — lower if entrenched SIs dominate
    "decision_speed":           0.10,   # Procurement velocity once sponsored
    "strategic_visibility":     0.10,   # Halo effect on Tredence brand if won
    "year1_acv_upside":         0.15,   # Plausible Year-1 ACV ceiling
}
assert abs(sum(WEIGHTS.values()) - 1.0) < 1e-9, "weights must sum to 1.0"


@dataclass
class Account:
    name: str
    scores: Dict[str, int]                    # dimension -> 1..5
    workstreams: List[Tuple[str, int, float]] # (workstream, fit_1_5, indicative Y1 ACV $M)
    notes: str = ""

    def weighted_score(self) -> float:
        return sum(self.scores[k] * w for k, w in WEIGHTS.items())

    def top_workstream(self) -> Tuple[str, int, float]:
        return max(self.workstreams, key=lambda x: (x[1], x[2]))

    def total_indicative_acv(self) -> Tuple[float, float]:
        """Return (sum_of_top_two_ACV, sum_of_all_ACV) in $M."""
        sorted_w = sorted(self.workstreams, key=lambda x: -x[2])
        top_two = sum(x[2] for x in sorted_w[:2])
        total = sum(x[2] for x in self.workstreams)
        return top_two, total


# --------------------------------------------------------------------------
# Account profiles — encoded from the three dockets.
# Scoring rationale lives in the dockets; this is the working set used for
# pursuit prioritisation discussions.
# --------------------------------------------------------------------------

VISA = Account(
    name="Visa",
    scores={
        "near_term_demand":        4,
        "capability_fit":          4,
        "tech_stack_alignment":    4,   # Databricks present; multi-cloud
        "displacement_difficulty": 3,   # entrenched Accenture/Deloitte; harder
        "decision_speed":          2,   # 6-9 mo procurement for new partners
        "strategic_visibility":    5,   # tier-1 brand halo
        "year1_acv_upside":        4,   # $4-7M Y1
    },
    workstreams=[
        ("VAS analytics build-out (Databricks-led)",                    5, 2.25),
        ("Pismo integration data & MLOps",                              5, 3.00),
        ("GenAI for Visa Consulting & Analytics",                       4, 1.50),
        ("Disputes automation (Verifi)",                                4, 1.50),
        ("Trusted Agent Protocol signals model",                        3, 1.00),
    ],
    notes="Long sales cycle, tier-1 halo, MLOps standardisation is the sweet spot.",
)

MASTERCARD = Account(
    name="Mastercard",
    scores={
        "near_term_demand":        5,   # services growth +25% in Q3 FY25
        "capability_fit":          5,   # public posture on AI + Databricks confirmed
        "tech_stack_alignment":    5,   # Databricks + Azure + Microsoft alliance
        "displacement_difficulty": 3,   # Accenture/Deloitte entrenched but service-line plural
        "decision_speed":          3,   # services org buys faster
        "strategic_visibility":    5,
        "year1_acv_upside":        4,   # $5-8M Y1
    },
    workstreams=[
        ("GenAI for Mastercard Services productisation",                5, 2.50),
        ("Recorded Future / Threat Intelligence data integration",      5, 2.25),
        ("DI Pro MLOps & explainability",                                5, 1.75),
        ("Agent Pay engineering acceleration",                           4, 1.50),
        ("Dynamic Yield + Test & Learn analytics",                       4, 1.00),
    ],
    notes="Highest-fit account; services org is buyer-friendly; Microsoft alliance is a tailwind.",
)

FISERV = Account(
    name="Fiserv",
    scores={
        "near_term_demand":        5,   # One Fiserv reset + AI-ops explicit
        "capability_fit":          5,   # ops AI + Clover + DNA→Finxact migration fit
        "tech_stack_alignment":    4,   # multi-cloud; some Azure traction
        "displacement_difficulty": 2,   # heterogeneous SIs, more plural — easier to enter
        "decision_speed":          3,   # leadership reset volatile; could go fast or slow
        "strategic_visibility":    4,
        "year1_acv_upside":        5,   # $6-10M Y1
    },
    workstreams=[
        ("One Fiserv operational AI programme",                          5, 3.00),
        ("Clover GenAI features & merchant analytics",                   5, 2.25),
        ("Data and MLOps unification",                                   5, 2.50),
        ("DNA → Finxact migration acceleration",                         4, 2.00),
        ("Embedded-finance productisation",                              4, 1.50),
    ],
    notes="Highest Y1 ACV ceiling; longest sales cycle; leadership reset creates partner-procurement window.",
)

ACCOUNTS: List[Account] = [VISA, MASTERCARD, FISERV]


# --------------------------------------------------------------------------
# Output 1: console summary
# --------------------------------------------------------------------------

def render_console(accounts: List[Account]) -> None:
    print("\n" + "=" * 78)
    print(" TREDENCE  /  ACCOUNT PURSUIT PRIORITISATION ".center(78, "="))
    print("=" * 78)
    print()
    print(f"{'Account':<12} {'Weighted':>10} {'Top 2 ACV ($M)':>16} {'Total ACV ($M)':>16}")
    print("-" * 78)

    ranked = sorted(accounts, key=lambda a: -a.weighted_score())
    for a in ranked:
        top_two_acv, total_acv = a.total_indicative_acv()
        print(f"{a.name:<12} {a.weighted_score():>10.2f} "
              f"{top_two_acv:>16.2f} {total_acv:>16.2f}")
    print()

    print("Dimension scores (1-5):")
    print("-" * 78)
    headers = ["Dimension"] + [a.name for a in accounts] + ["Weight"]
    print("{:<28} {:>10} {:>10} {:>10} {:>8}".format(*headers))
    for dim, w in WEIGHTS.items():
        row = [dim.replace("_", " ").title()] + \
              [str(a.scores[dim]) for a in accounts] + [f"{w:.0%}"]
        print("{:<28} {:>10} {:>10} {:>10} {:>8}".format(*row))
    print()

    print("Recommended lead workstream by account:")
    print("-" * 78)
    for a in accounts:
        ws_name, ws_fit, ws_acv = a.top_workstream()
        print(f"  {a.name:<12} → {ws_name}")
        print(f"  {'':<12}   fit {ws_fit}/5, Year-1 ACV ${ws_acv:.2f}M")
        if a.notes:
            print(f"  {'':<12}   note: {a.notes}")
        print()


# --------------------------------------------------------------------------
# Output 2: Excel workbook (uses openpyxl if available; otherwise CSV)
# --------------------------------------------------------------------------

def render_xlsx(accounts: List[Account], path: str) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    except ImportError:
        print(f"[note] openpyxl not available; writing CSV instead → {path}.csv",
              file=sys.stderr)
        _render_csv(accounts, path + ".csv")
        return

    wb = Workbook()
    NAVY = "0E2A4E"
    GOLD = "B8893A"
    LIGHT = "F2F4F8"

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=NAVY)
    accent_fill = PatternFill("solid", fgColor=LIGHT)
    thin = Side(border_style="thin", color="B5B5B5")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    def write_header(ws, row, cols):
        for c, v in enumerate(cols, start=1):
            cell = ws.cell(row=row, column=c, value=v)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = box

    # Sheet 1 — Scorecard
    ws = wb.active
    ws.title = "Scorecard"
    write_header(ws, 1, ["Dimension", "Visa", "Mastercard", "Fiserv", "Weight"])
    for r, (dim, w) in enumerate(WEIGHTS.items(), start=2):
        ws.cell(row=r, column=1, value=dim.replace("_", " ").title()).border = box
        for c, a in enumerate(accounts, start=2):
            ws.cell(row=r, column=c, value=a.scores[dim]).border = box
            if r % 2 == 0:
                ws.cell(row=r, column=c).fill = accent_fill
        ws.cell(row=r, column=5, value=w).number_format = "0%"
        ws.cell(row=r, column=5).border = box

    summary_row = 2 + len(WEIGHTS) + 1
    ws.cell(row=summary_row, column=1, value="Weighted score").font = Font(bold=True)
    for c, a in enumerate(accounts, start=2):
        ws.cell(row=summary_row, column=c, value=round(a.weighted_score(), 2))
        ws.cell(row=summary_row, column=c).font = Font(bold=True, color=NAVY)

    ws.cell(row=summary_row + 1, column=1, value="Rank").font = Font(bold=True)
    ranked = sorted(accounts, key=lambda a: -a.weighted_score())
    for a in accounts:
        rank = ranked.index(a) + 1
        c = 2 + accounts.index(a)
        ws.cell(row=summary_row + 1, column=c, value=rank)

    # widths
    ws.column_dimensions["A"].width = 30
    for col_letter in ["B", "C", "D", "E"]:
        ws.column_dimensions[col_letter].width = 16

    # Sheet 2 — Workstreams
    ws2 = wb.create_sheet("Workstreams")
    write_header(ws2, 1, ["Account", "Workstream", "Fit (1-5)", "Year-1 ACV ($M)"])
    r = 2
    for a in accounts:
        for ws_name, fit, acv in sorted(a.workstreams, key=lambda x: -x[2]):
            ws2.cell(row=r, column=1, value=a.name).border = box
            ws2.cell(row=r, column=2, value=ws_name).border = box
            ws2.cell(row=r, column=3, value=fit).border = box
            ws2.cell(row=r, column=4, value=acv).border = box
            ws2.cell(row=r, column=4).number_format = '"$"#,##0.00"M"'
            if r % 2 == 0:
                for col in range(1, 5):
                    ws2.cell(row=r, column=col).fill = accent_fill
            r += 1
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 52
    ws2.column_dimensions["C"].width = 12
    ws2.column_dimensions["D"].width = 18

    # Sheet 3 — Rubric documentation
    ws3 = wb.create_sheet("Rubric")
    write_header(ws3, 1, ["Dimension", "Weight", "What 1 means", "What 5 means"])
    rubric_doc = [
        ("Near-term demand",        WEIGHTS["near_term_demand"],
         "Buyer is in cost-cut mode, no active AI spend.",
         "Buyer is actively committing to multi-quarter AI workstreams now."),
        ("Capability fit",          WEIGHTS["capability_fit"],
         "Tredence overlap with workload is incidental.",
         "Workload is a precise match for Tredence's strongest service line."),
        ("Tech stack alignment",    WEIGHTS["tech_stack_alignment"],
         "Account is on incompatible stack (e.g. proprietary mainframe).",
         "Databricks/Azure/AWS/Microsoft posture matches Tredence delivery."),
        ("Displacement difficulty", WEIGHTS["displacement_difficulty"],
         "Heavily incumbent SIs locked into multi-year contracts.",
         "Multiple SI relationships, room for capability-led entry."),
        ("Decision speed",          WEIGHTS["decision_speed"],
         "Procurement 9+ months for net new partners.",
         "Sponsored project funds available; first PO in <90 days possible."),
        ("Strategic visibility",    WEIGHTS["strategic_visibility"],
         "Account is niche or unknown externally.",
         "Tier-1 brand whose case study materially helps Tredence growth."),
        ("Year-1 ACV upside",       WEIGHTS["year1_acv_upside"],
         "Year-1 ceiling < $1M.",
         "Year-1 ceiling > $7M."),
    ]
    for r, (dim, w, lo, hi) in enumerate(rubric_doc, start=2):
        ws3.cell(row=r, column=1, value=dim).border = box
        ws3.cell(row=r, column=2, value=w).number_format = "0%"
        ws3.cell(row=r, column=2).border = box
        ws3.cell(row=r, column=3, value=lo).border = box
        ws3.cell(row=r, column=4, value=hi).border = box
        ws3.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="top")
        ws3.cell(row=r, column=4).alignment = Alignment(wrap_text=True, vertical="top")
        if r % 2 == 0:
            for col in range(1, 5):
                ws3.cell(row=r, column=col).fill = accent_fill
        ws3.row_dimensions[r].height = 36
    ws3.column_dimensions["A"].width = 24
    ws3.column_dimensions["B"].width = 10
    ws3.column_dimensions["C"].width = 44
    ws3.column_dimensions["D"].width = 44

    # Ensure parent directory exists before saving
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    print(f"[ok] wrote workbook → {path}")


def _render_csv(accounts: List[Account], path: str) -> None:
    import csv
    with open(path, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Dimension"] + [a.name for a in accounts] + ["Weight"])
        for dim, weight in WEIGHTS.items():
            w.writerow([dim.replace("_", " ").title()]
                       + [a.scores[dim] for a in accounts]
                       + [f"{weight:.0%}"])
        w.writerow([])
        w.writerow(["Weighted score"] + [round(a.weighted_score(), 2) for a in accounts] + [""])
    print(f"[ok] wrote csv → {path}")


# --------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(description="Tredence account pursuit scorer")
    parser.add_argument("--no-xlsx", action="store_true", help="Skip writing the .xlsx output")
    parser.add_argument("--xlsx", default="outputs/08_Account_Scoring_Matrix.xlsx",
                        help="Output workbook path (default: outputs/08_Account_Scoring_Matrix.xlsx)")
    args = parser.parse_args()

    render_console(ACCOUNTS)
    if not args.no_xlsx:
        render_xlsx(ACCOUNTS, args.xlsx)
    return 0


if __name__ == "__main__":
    sys.exit(main())

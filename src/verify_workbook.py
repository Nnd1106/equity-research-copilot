"""Catch formula bugs in a generated financial-model workbook before a human
ever has to open it and notice a #VALUE! cell.

This actually calculates every formula in the workbook (via the `formulas`
package) rather than just reading formula text, so it catches the class of
bug where a formula is syntactically fine but a cell it reads has been
silently overwritten with text (exactly what happened when a hardcoded note
column collided with a live projected-year value -- see git history on
financial_model.py for two real instances of this).

Errors are split into two buckets:

- STRUCTURAL (#VALUE!, #REF!, #NAME?, #NUM!, #NULL!): these should never
  happen in a workbook built entirely from openpyxl-written formulas over
  known row/column layouts. Any instance is treated as a real bug in the
  model-building code, not a data problem, and fails the run.
- DATA-GAP (#DIV/0!, #N/A): these can legitimately occur when a company's
  source filing is missing a figure this model needs (e.g. zero historical
  equity), which the workbook already flags visibly elsewhere (orange
  border + comment). These are reported but do not fail the run.

Usage: python -m src.verify_workbook <path-to-financial_model.xlsx>
Exit code: 0 if no structural errors, 1 otherwise.
"""
from __future__ import annotations

import sys

STRUCTURAL_MARKERS = ("#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!")
DATA_GAP_MARKERS = ("#DIV/0!", "#N/A")


def check_workbook(path: str) -> int:
    import formulas

    print(f"[verify_workbook] loading and calculating every formula in {path}...")
    xl = formulas.ExcelModel().loads(path).finish()
    solution = xl.calculate()

    structural: dict[str, str] = {}
    data_gap: dict[str, str] = {}
    for key, cell in solution.items():
        try:
            value = cell.value
        except Exception:
            value = cell
        text = str(value)
        if any(m in text for m in STRUCTURAL_MARKERS):
            structural[key] = text
        elif any(m in text for m in DATA_GAP_MARKERS):
            data_gap[key] = text

    if data_gap:
        print(f"\n[verify_workbook] {len(data_gap)} data-gap error(s) "
              f"(#DIV/0!/#N/A -- expected when the source filing is missing a figure, "
              f"already flagged elsewhere in the workbook; not treated as a build failure):")
        for key in sorted(data_gap)[:30]:
            print(f"  {key}  {data_gap[key]}")
        if len(data_gap) > 30:
            print(f"  ... and {len(data_gap) - 30} more")

    if structural:
        print(f"\n[verify_workbook] FAIL: {len(structural)} structural formula error(s) "
              f"(#VALUE!/#REF!/#NAME?/#NUM!/#NULL!) -- these indicate a real bug in the "
              f"model-building code (e.g. a note or label silently overwriting a live "
              f"formula cell), not a data-extraction gap:")
        for key in sorted(structural)[:50]:
            print(f"  {key}  {structural[key]}")
        if len(structural) > 50:
            print(f"  ... and {len(structural) - 50} more")
        return 1

    print("\n[verify_workbook] PASS: no structural formula errors found.")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: python -m src.verify_workbook <path-to-financial_model.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(check_workbook(sys.argv[1]))

#!/usr/bin/env python3
"""One Spreadsheet Formula That Saves an Hour.

Month-end reconciliation is usually an hour of ticking invoice numbers
off against a payments list, one row at a time, hoping tired eyes do
not skip one. The guide this program writes replaces that whole chore
with a single Excel 365 cell: MATCH looks every issued invoice up in
the paid list, ISNA keeps the ones with no match, FILTER drops the
blanks, UNIQUE removes repeats, SORT tidies the result, and IFERROR
turns the empty case into a plain "All paid" instead of an error.
Paste it once and the unpaid list spills, sorted, ready to chase.
"""

import os
from pathlib import Path

FORMULA = (
    '=IFERROR(SORT(UNIQUE(FILTER(A2:A1000,'
    '(A2:A1000<>"")*ISNA(MATCH(A2:A1000,C2:C1000,0))))),"All paid")'
)


def guide_lines() -> list[str]:
    """The four required parts: formula, example, when, checklist."""
    return [
        "Find every unpaid invoice in one cell (Excel 365)",
        "Paste in E2:",
        FORMULA,
        "It spills the sorted invoices from A that have no match in the",
        "paid list C: no helper column, no ticking off hundreds of rows",
        "by eye at month-end, and it updates as payments land in C.",
        "",
        "A Invoices | C Paid  | E Result",
        "INV-101    | INV-102 | INV-101",
        "INV-102    | INV-104 | INV-103",
        "INV-103    |         |",
        "INV-104    |         |",
        "",
        "When: reconciling invoices issued against payments received,",
        "weekly or at month-end, before sending payment reminders.",
        "Checklist:",
        "- #SPILL!: clear the cells below E2; the answer needs room.",
        "- Shows unpaid but was paid: trailing spaces, or text \"101\"",
        "  against number 101, never match; use one format in both lists.",
        "- Rows past 1000 are ignored: extend both ranges together.",
        "- Keep headers in row 1 (ranges start at row 2); blanks in",
        "  either list are skipped, duplicates collapse to one line.",
    ]


def output_directory() -> Path:
    """Where entry.txt belongs, in the harness's own order."""
    for variable in ("MAKEFUN_OUTPUT_DIR", "OUTPUT_DIR"):
        value = os.environ.get(variable)
        if value:
            return Path(value)
    return Path("/output")


def main() -> None:
    text = "\n".join(guide_lines())
    # Gate: UTF-8 text of 1 to 1000 characters, not only white space.
    if not 1 <= len(text) <= 1000:
        raise ValueError(f"entry must be 1-1000 characters, got {len(text)}")
    if not text.strip():
        raise ValueError("entry must not be only white space")
    # The example must agree with the formula: of INV-101..104 issued,
    # INV-102 and INV-104 are paid, so exactly 101 and 103 spill.
    issued = ["INV-101", "INV-102", "INV-103", "INV-104"]
    paid = {"INV-102", "INV-104"}
    spilled = sorted({inv for inv in issued if inv not in paid})
    assert spilled == ["INV-101", "INV-103"], spilled
    destination = output_directory()
    destination.mkdir(parents=True, exist_ok=True)
    (destination / "entry.txt").write_text(text + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""Entry for the make.fun spreadsheet-formula bounty.

The entry is one Excel 365 anti-join formula: it spills the invoices
that are not yet paid, oldest due date first, and shrinks by itself
as paid invoice IDs are added. IFERROR turns the empty result into
the words All paid instead of a #CALC! error.

Running this file writes the entry text to /output/entry.txt.
Standard library only.
"""
import os

NL = chr(10)

LINES = [
    "Unpaid-invoice chase list (Excel 365), no helper column.",
    "A1:D1 Invoice|Customer|Due|Amount; F1 Paid IDs, paid IDs under F2. Paste in H2:",
    '=IFERROR(SORT(FILTER(A2:D1001,(A2:A1001<>"")*ISNA(MATCH(A2:A1001,F2:F1001,0))),3,TRUE),"All paid")',
    "Example:",
    "INV-101 Ana 2026-01-05 420",
    "INV-102 Bo 2026-01-03 180",
    "INV-103 Cy 2026-01-04 260",
    "Paid F2: INV-103",
    "Spills from H2, oldest due first:",
    "INV-102 Bo 2026-01-03 180",
    "INV-101 Ana 2026-01-05 420",
    "When: month-end collections. Ticking 1,000 invoices against 1,000 payments by eye eats an hour; paste once instead - each ID added to F vanishes from the list, so it shrinks itself, oldest first.",
    'Checklist: IDs must match exactly - trailing spaces/text-vs-number never match; TRIM/retype both sides. Due = real dates, not text, or sorting lies. Keep H:K under H2 empty or #SPILL!. Blank rows skipped by the A<>"" test. Past row 1001 extend both 1001s together. Add an ID to F only when paid in full - part-payments vanish too. None unpaid: All paid, no error.',
]

ENTRY = NL.join(LINES)


def main():
    assert 1 <= len(ENTRY) <= 1000, len(ENTRY)
    assert ENTRY.strip(), "entry must not be whitespace only"
    assert 1 <= len(ENTRY.encode("utf-8")) <= 1000
    assert ENTRY.count("=IFERROR(SORT(FILTER(") == 1
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as fh:
        fh.write(ENTRY)
    print("wrote /output/entry.txt chars:", len(ENTRY),
          "bytes:", len(ENTRY.encode("utf-8")))


if __name__ == "__main__":
    main()

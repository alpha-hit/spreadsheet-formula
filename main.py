"""One Spreadsheet Formula That Saves an Hour - make.fun entry.

Gate: the program writes one text to /output/entry.txt, UTF-8, 1 to 1000
characters. The judge weighs, in order: one reusable formula with a tiny
example table, a when-to-use line and an error checklist; whether the
formula works exactly as written; how much manual work it saves; how
clear the example is; whether the checklist catches real traps.

Three ORIGINAL candidates drafted in-session:

A (rejected - the one-cell pivot):
   Google Sheets QUERY grouping sales by customer with SUM and ORDER BY.
   It works and saves real time, but the live field is already full of
   QUERY pivots and one-cell sales reports; against near-identical
   entries it wins nothing on freshness.

B (rejected - duplicate-payment finder):
   Excel FILTER over COUNTIFS on supplier+amount+date to surface rows
   paid twice. Surprising and valuable, but legitimate repeats (monthly
   rent, identical subscriptions) make its output a suspect list, not an
   answer, and the formula is long enough to invite a syntax slip.

C (CHOSEN - the reconciliation killer):
   =FILTER(A2:A500,(A2:A500<>"")*ISNA(MATCH(A2:A500,B2:B500,0)))
   Month-end bank reconciliation is the classic lost hour: 400 bank
   lines ticked by eye against the ledger. This spills exactly the bank
   references with no ledger match - the only rows needing a human.
   Short, exact in Excel 365, and the checklist traps (leading zeros,
   trailing spaces, range ends, #CALC!, #SPILL!) are the ones that
   actually bite during a real reconciliation.

The entry text is written verbatim to /output/entry.txt when that
directory exists, and to ./entry.txt beside this file otherwise.
"""

import os

ENTRY = """THE RECONCILIATION KILLER (Excel 365)
Bank refs in A, ledger refs in B. Paste in D2:
=FILTER(A2:A500,(A2:A500<>"")*ISNA(MATCH(A2:A500,B2:B500,0)))
It spills every bank line with NO ledger match - the list you used to find by ticking ~400 rows by eye at month-end. Swap A and B to list ledger-only lines instead.

Example (A bank | B ledger -> result)
TXN-101 | TXN-101 -> TXN-103
TXN-102 | TXN-102 -> TXN-105
TXN-103 | TXN-104
TXN-104 |
TXN-105 |

When: any "in list 1 but not list 2?" hour - bank recs, stock counts, missing homework.

Error checklist
- #CALC! = zero unmatched rows: fully reconciled, not broken.
- Text "00123" never matches number 123. Format both columns alike.
- "TXN-103 " (trailing space) never matches "TXN-103". Clean exports first.
- Rows past 500 are invisible. Extend BOTH ranges to the same last row.
- Refs must be unique IDs; repeats need a combined key (ref+amount).
- Keep cells under D2 empty or the spill dies with #SPILL!."""


def main() -> None:
    assert 1 <= len(ENTRY) <= 1000, len(ENTRY)
    if os.path.isdir("/output"):
        target = "/output/entry.txt"
    else:
        target = os.path.join(os.path.dirname(os.path.abspath(__file__)), "entry.txt")
    with open(target, "w", encoding="utf-8") as fh:
        fh.write(ENTRY + "\n")
    print(f"wrote {len(ENTRY)} chars to {target}")


if __name__ == "__main__":
    main()

# Internal blind tournament — One Spreadsheet Formula That Saves an Hour

Eight candidates from different angles, judged blind round-robin (28 pairings)
on the published criteria, in order: (1) works exactly as written,
(2) real manual work saved, (3) example clarity, (4) error checklist realism.

## Candidates

- **A. Reconciliation — missing between two lists (Sheets/Excel 365)**
  `=IFERROR(UNIQUE(FILTER(A2:A1000,(A2:A1000<>"")*(COUNTIF(C2:C1000,A2:A1000)=0))),"All matched")`
  Every ID in A absent from C, deduplicated, spilling from one cell.
- **B. Pivot replacement (Sheets QUERY)**
  `=QUERY(A2:C1000,"select A,sum(C) where A<>'' group by A order by sum(C) desc label sum(C) 'Total'",0)`
  Sales total per rep. Saves pivot rebuilds, but QUERY header/label syntax is
  brittle and the example needs more rows to read clearly.
- **C. Overdue unpaid invoices (Sheets/Excel 365)**
  `=FILTER(A2:C1000,(C2:C1000<TODAY())*(D2:D1000=""))`
  Useful but narrow, TODAY() makes the example date-dependent, and two
  visible entries already use this angle.
- **D. Multi-criteria price lookup (Excel 365)**
  `=XLOOKUP(E2&"|"&F2,A2:A1000&"|"&B2:B1000,C2:C1000,"not found")`
  Works, but concatenation collisions and per-row dragging weaken the
  "hour back" claim; lookup is a lookup, not a whole chore deleted.
- **E. Clean a messy import (Sheets)**
  `=ARRAYFORMULA(IF(A2:A1000="","",PROPER(TRIM(A2:A1000))))`
  Correct and tidy, but cosmetic — minutes saved, not an hour, and PROPER
  mangles names like McDonald.
- **F. Expiring within 30 days (Sheets/Excel 365)**
  `=FILTER(A2:B1000,(B2:B1000>=TODAY())*(B2:B1000<=TODAY()+30))`
  Clean, but a subset of C's angle and equally date-volatile in examples.
- **G. Unique categories per customer (Sheets, drag down)**
  `=TEXTJOIN(", ",TRUE,UNIQUE(FILTER($B$2:$B$1000,$A$2:$A$1000=A2)))`
  Clever, but must be dragged per customer and TEXTJOIN/UNIQUE nesting is
  the hardest example to verify at a glance.
- **H. Monthly totals summary (Sheets/Excel, drag 12 rows)**
  `=SUMIFS($C$2:$C$1000,$B$2:$B$1000,">="&A2,$B$2:$B$1000,"<"&EDATE(A2,1))`
  Reliable, but well-known, needs 12 dragged rows plus a month column
  prepared first — setup eats the saving.

## Round-robin records (W-L)

| Candidate | W-L |
|---|---|
| A. Reconciliation missing-list | **7-0** |
| B. QUERY pivot | 5-2 |
| C. Overdue invoices | 4-3 |
| H. Monthly SUMIFS | 4-3 |
| F. Expiring soon | 3-4 |
| D. Multi-criteria XLOOKUP | 3-4 |
| G. TEXTJOIN unique per customer | 2-5 |
| E. Clean import | 0-7 |

## Why A won every pairing

- **Works exactly as written** on both named platforms (FILTER/UNIQUE/
  COUNTIF/IFERROR, comma separators, no add-ins); blanks excluded,
  duplicates collapsed, no-match case returns "All matched" instead of an
  error — no rival handled its empty case as cleanly.
- **Biggest real saving**: reconciliation (bank vs ledger, orders vs
  shipments, roster vs attendance) is a recurring eyeball-1,000-rows chore;
  one paste deletes it, and swapping A/C finds the reverse gaps too.
- **Clearest example**: four bank rows (incl. a duplicate), two ledger
  rows, two spilled results — the rule reads at a glance and the duplicate
  proves UNIQUE is doing something.
- **Checklist traps are the real ones**: spill blockage, inconsistently
  typed IDs, header row, range ceiling, duplicate collapsing.

## Verification of the winning example

A = INV-101, INV-102, INV-103, INV-102; C = INV-102, INV-104.
COUNTIF(C, each A) = 0,1,0,1 → FILTER keeps INV-101, INV-103 (blank rows
excluded by `A2:A1000<>""`) → UNIQUE leaves INV-101, INV-103 in first-seen
order. Simulated in Python with the same semantics: `['INV-101', 'INV-103']`.
If every A were in C, FILTER errors (#N/A Sheets / #CALC! Excel) and
IFERROR returns "All matched".

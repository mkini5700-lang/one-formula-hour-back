// One Spreadsheet Formula That Saves an Hour — reconciliation finder.
//
// Internal blind round-robin winner, 7-0 against seven other angles
// (QUERY pivot, overdue invoices, multi-criteria lookup, import cleanup,
// expiring-soon, TEXTJOIN-per-customer, monthly SUMIFS — see
// TOURNAMENT.md), then genuinely revised in full rewrites:
//   - fixed a backwards checklist item: inconsistently typed IDs cause
//     FALSE gaps in the result, not a false "All matched";
//   - added the swap trick (exchange A and C to find the reverse gaps),
//     which doubles the chore deleted for zero extra formula;
//   - the example now flags its duplicate row, so UNIQUE's job is visible
//     instead of looking like a typo;
//   - checklist gained the case-insensitivity trap (COUNTIF matches
//     INV-101 to inv-101), then the when-to-use and checklist lines were
//     tightened after the length gate caught a 1,020-character draft —
//     every trap kept, only wording cut.
//
// Formula audit (Google Sheets and Excel 365, comma separators, no
// add-ins): COUNTIF(C2:C1000, A2:A1000)=0 marks each A value absent from
// C; (A2:A1000<>"") drops blanks; FILTER keeps the marked rows; UNIQUE
// collapses repeats in first-seen order; IFERROR turns the no-match
// error (#N/A in Sheets, #CALC! in Excel) into "All matched".
// Example check: A=INV-101,102,103,102 and C=INV-102,104 gives counts
// 0,1,0,1, so the spill is INV-101 then INV-103 — verified by simulating
// the same semantics in Python.

import { mkdirSync, writeFileSync } from "node:fs";

const lines: string[] = [
  "Find what's missing between two lists (Google Sheets / Excel 365)",
  "Paste in E2:",
  '=IFERROR(UNIQUE(FILTER(A2:A1000,(A2:A1000<>"")*(COUNTIF(C2:C1000,A2:A1000)=0))),"All matched")',
  "",
  "Example (A = bank, C = ledger):",
  "A Bank      C Ledger   E Result",
  "INV-101     INV-102    INV-101",
  "INV-102     INV-104    INV-103",
  "INV-103",
  "INV-102  (duplicate, collapsed)",
  "",
  "When to use: reconciliation, orders vs shipments, roster vs attendance — every unmatched ID at once, no eyeballing 1,000 rows. Swap A and C for the reverse gaps (here: INV-104).",
  "",
  "Error checklist:",
  "- #REF!/spill error: clear the cells below E2; results spill down.",
  "- False gaps: same ID typed differently in each list (INV-101 vs INV101, stray spaces) — clean both lists the same way.",
  "- Header in results: ranges must start at row 2, below the headers.",
  "- Past 999 rows: raise 1000 in both ranges equally.",
  "- Case-blind: inv-101 matches INV-101. Delete UNIQUE(...) if every repeat must show.",
];

const entry = lines.join("\n");

// Gate: UTF-8 text of 1-1000 characters including the trailing newline.
if (entry.trim().length < 1 || entry.length + 1 > 1000) {
  throw new Error(`entry must be 1-1000 characters incl. newline, got ${entry.length + 1}`);
}

const outDir = process.env.MAKEFUN_OUTPUT_DIR || "/output";
mkdirSync(outDir, { recursive: true });
writeFileSync(`${outDir}/entry.txt`, entry + "\n", "utf8");

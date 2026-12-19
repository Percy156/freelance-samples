# Sample 3: Add fields to a live Excel workbook, then prove nothing broke

**Gig it shows:** "Add columns or fields to my spreadsheet without breaking my formulas" (e.g. Freelancer P01, $250-750).

```bash
python3 xlsx_audit.py demo                    # build demo workbook, add 2 fields safely, audit -> PASS
python3 xlsx_audit.py before.xlsx after.xlsx  # audit any edit of a client's file
```

The auditor snapshots every **formula, dropdown (data validation), conditional format and named range** in the original and edited workbooks, then checks that:
- every original formula still exists (moved is fine) and **still reads the same data**, which catches references that shifted silently;
- every dropdown and conditional-format rule still covers the same column;
- the workbook has no `#REF!` errors.

| Edit | Result |
|---|---|
| Safe method: new "Preferred contact time" and "Loyalty tier" columns with their own dropdowns, placed after the data block, summary cells moved right | **PASS**: 12 formulas, the dropdown, the conditional format and the `Managers` named range all intact |
| Naive method: insert 2 columns in the middle with a script | **FAIL**: 12 problems, e.g. `=SUM(D2:D6)` now sums an empty column and the tier formulas read blanks |

The client gets the edited workbook plus this audit report, as evidence that their lookups and dropdowns still work.
Limits: cross-sheet references are checked by formula text, not by value; macros (VBA) are not inspected.

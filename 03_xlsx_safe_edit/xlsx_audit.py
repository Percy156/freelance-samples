"""Prove an Excel edit broke nothing: snapshot every formula, dropdown, conditional
format and named range in two workbooks and diff them.

Usage:
  python3 xlsx_audit.py before.xlsx after.xlsx      # prints a diff report, exit 1 if anything broke
  python3 xlsx_audit.py demo                        # builds a demo workbook, adds 2 columns, audits

Why: inserting columns in a workbook full of VLOOKUPs, dropdowns and conditional
formatting is where things silently break (#REF!, shifted ranges, lost validation).
The safe pattern used here: add the new fields to the right of the existing block
(nothing shifts), copy validation/formatting rules onto the new columns, then run
this audit to show the client every original rule still works.
"""
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation


def snapshot(path):
    wb = load_workbook(path)  # formulas as text, not cached values
    snap = {"formulas": {}, "validations": {}, "cond_formats": {}, "names": {}, "errors": []}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    snap["formulas"][f"{ws.title}!{c.coordinate}"] = v
                if isinstance(v, str) and "#REF!" in v:
                    snap["errors"].append(f"{ws.title}!{c.coordinate}: {v}")
        for dv in ws.data_validations.dataValidation:
            snap["validations"][f"{ws.title}:{dv.type}:{dv.formula1}"] = str(dv.sqref)
        for rng, rules in ws.conditional_formatting._cf_rules.items():
            for r in rules:
                snap["cond_formats"][f"{ws.title}:{r.type}:{r.operator}:{r.formula}"] = str(rng.sqref)
    dns = wb.defined_names
    items = dns.items() if hasattr(dns, "items") else ((d.name, d) for d in dns.definedName)
    for name, dn in items:
        snap["names"][name] = dn.attr_text
    return snap


REF = re.compile(r"(?<![A-Za-z_!])\$?([A-Z]{1,3})\$?([0-9]+)(?![0-9(])")


def ref_values(wb, sheet, formula):
    """Values of the plain same-sheet cells a formula reads (ranges: their two corners)."""
    ws = wb[sheet]
    return [ws[f"{c}{r}"].value for c, r in REF.findall(formula)]


def header_of(wb, sheet, sqref):
    first = str(sqref).split()[0].split(":")[0]
    col = re.match(r"[A-Z]+", first).group(0)
    return wb[sheet][f"{col}1"].value


def diff(before, after):
    a, b = snapshot(before), snapshot(after)
    wa, wb_ = load_workbook(before), load_workbook(after)
    problems, notes = [], []
    # every formula must still read the same data it read before (catches shifted references)
    b_by_text = {}
    for k, v in b["formulas"].items():
        b_by_text.setdefault((k.split("!")[0], v), []).append(k)
    for k, v in a["formulas"].items():
        sheet = k.split("!")[0]
        cands = [k] if k in b["formulas"] else b_by_text.get((sheet, v), [])
        if not cands:
            continue  # reported below as missing/changed
        target = cands[0]
        if ref_values(wa, sheet, v) != ref_values(wb_, sheet, b["formulas"][target]):
            problems.append(f"BROKEN {k}: {v} now reads different cells' data (references shifted)")
    for kind in ("validations", "cond_formats"):
        for k, rng in a[kind].items():
            if k in b[kind]:
                sheet = k.split(":")[0]
                if header_of(wa, sheet, rng) != header_of(wb_, sheet, b[kind][k]):
                    problems.append(f"BROKEN {kind[:-1]} {k}: now applies to column "
                                    f"'{header_of(wb_, sheet, b[kind][k])}' instead of '{header_of(wa, sheet, rng)}'")
    new_cells = {k: v for k, v in b["formulas"].items() if k not in a["formulas"]}
    for k, v in list(a["formulas"].items()):
        if k not in b["formulas"]:
            moved_to = next((nk for nk, nv in new_cells.items() if nv == v and nk.split("!")[0] == k.split("!")[0]), None)
            if moved_to:
                notes.append(f"moved {k} -> {moved_to.split('!')[1]} (formula unchanged: {v})")
                b["formulas"][k] = v
                del new_cells[moved_to], b["formulas"][moved_to]
    for kind in ("formulas", "validations", "cond_formats", "names"):
        for k, v in a[kind].items():
            if k not in b[kind]:
                problems.append(f"MISSING {kind[:-1]}: {k} ({v})")
            elif b[kind][k] != v and kind == "formulas":
                problems.append(f"CHANGED formula {k}: {v}  ->  {b[kind][k]}")
            elif b[kind][k] != v:
                notes.append(f"range of {kind[:-1]} {k}: {v} -> {b[kind][k]}")
        added = set(b[kind]) - set(a[kind])
        if added:
            notes.append(f"{len(added)} new {kind}")
    problems += [f"#REF! in {e}" for e in b["errors"]]
    print(f"Checked {len(a['formulas'])} formulas, {len(a['validations'])} dropdown/validation rules, "
          f"{len(a['cond_formats'])} conditional formats, {len(a['names'])} named ranges.")
    for n in notes:
        print("  note:", n)
    if problems:
        print(f"FAIL: {len(problems)} problem(s)")
        for p in problems:
            print("  ", p)
        return 1
    print("PASS: every original formula, dropdown, conditional format and named range is intact.")
    return 0


def build_demo(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Customers"
    ws.append(["ID", "Name", "Region", "Spend", "Tier", "Region manager"])
    data = [(101, "Ada Park", "East", 1200), (102, "Ben Ortiz", "West", 340), (103, "Cy Lin", "East", 2750),
            (104, "Dee Shah", "North", 90), (105, "Eli Ford", "West", 610)]
    for i, (cid, n, r, s) in enumerate(data, start=2):
        ws.append([cid, n, r, s, f'=IF(D{i}>=1000,"Gold",IF(D{i}>=500,"Silver","Bronze"))',
                   f"=VLOOKUP(C{i},Managers,2,FALSE)"])
    ws["H1"], ws["H2"], ws["H3"] = "Total spend", "=SUM(D2:D6)", "=COUNTIF(E2:E6,\"Gold\")"
    dv = DataValidation(type="list", formula1='"East,West,North"')
    dv.add("C2:C200")
    ws.add_data_validation(dv)
    ws.conditional_formatting.add("D2:D200", CellIsRule(operator="greaterThan", formula=["1000"],
                                                       fill=PatternFill("solid", fgColor="C6EFCE")))
    m = wb.create_sheet("Lookups")
    for row in [("Region", "Manager"), ("East", "Kim"), ("West", "Rao"), ("North", "Diaz")]:
        m.append(row)
    from openpyxl.workbook.defined_name import DefinedName
    dn = DefinedName("Managers", attr_text="Lookups!$A$2:$B$4")
    try:
        wb.defined_names["Managers"] = dn          # openpyxl >= 3.1
    except (AttributeError, TypeError):
        wb.defined_names.append(dn)                # openpyxl 3.0
    wb.save(path)


def add_fields_safely(src, dst, fields):
    """Append new fields after the last used column of the customer block, with their own dropdowns."""
    wb = load_workbook(src)
    ws = wb["Customers"]
    last = 6  # end of the customer block (A:F); summary cells in H stay where they are
    # move the summary block right by len(fields) so the new columns sit next to the data
    # (cut/paste of formula cells referencing other cells keeps their references intact)
    ws.move_range("H1:H3", cols=len(fields), translate=False)
    for j, (name, options) in enumerate(fields, start=1):
        col = last + j
        ws.cell(1, col, name).font = Font(bold=True)
        if options:
            dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
            letter = ws.cell(1, col).column_letter
            dv.add(f"{letter}2:{letter}200")
            ws.add_data_validation(dv)
    wb.save(dst)


if __name__ == "__main__":
    if sys.argv[1:] == ["demo"]:
        build_demo("demo_before.xlsx")
        add_fields_safely("demo_before.xlsx", "demo_after.xlsx",
                          [("Preferred contact time", ["Morning", "Afternoon", "Evening"]),
                           ("Loyalty tier", ["None", "Silver", "Gold", "Platinum"])])
        print("Built demo_before.xlsx and demo_after.xlsx (2 fields added)\n")
        sys.exit(diff("demo_before.xlsx", "demo_after.xlsx"))
    sys.exit(diff(sys.argv[1], sys.argv[2]))

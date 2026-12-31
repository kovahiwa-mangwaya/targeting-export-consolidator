#!/usr/bin/env python3
"""Consolidate fileTargeting exports into one workbook per TA.

    pip install openpyxl
    python consolidate_targeting.py "EXPORTED FILES" -o CONSOLIDATED -d "Blantyre"

The input folder must contain one sub-folder per TA holding the .xlsx exports.

To remove records with a repeated formCode: type REMOVE in column A of the
Duplicate_formCodes sheet, save, close Excel, then run
    python consolidate_targeting.py CONSOLIDATED --apply
Run that before re-running the consolidation, which overwrites your marks.

Households are matched on External Household Code. When a code appears more
than once in a TA, the copy from the latest export date is kept, and every
copy that differs is listed on the Review sheet so you can check it.
"""
import argparse
import re
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font

LOC = "targeting_location"
ROSTER = "targeting_hh_info_roster"
PAY = "targeting_hh_info_roster-pr"
INFO = "targeting_interview_information"
SHEETS = [LOC, ROSTER, PAY, INFO]


def text(v):
    return "" if v is None else str(v).strip()


def col(columns, suffix):
    """Find a column by the part after '|' (e.g. 'targeting_..._cell_phone')."""
    for c in columns:
        if c.split("|")[-1].endswith(suffix):
            return c
    raise KeyError(f"column ending '{suffix}' not found")


def export_stamp(path):
    """File names look like <device>_v2p3_<YYYYMMDD><time>-fileTargeting..."""
    m = re.search(r"_(20\d{6})(\d*)-", path.name)
    return (m.group(1), m.group(2)) if m else ("", "")


def read_export(path):
    """Return {sheet key: (title, columns, rows as dicts)} for one workbook."""
    wb = load_workbook(path, read_only=True, data_only=True)
    out = {}
    for ws in wb.worksheets:
        ws.reset_dimensions()  # some exports record the wrong sheet size
        rows = [r for r in ws.iter_rows(values_only=True)
                if any(text(v) for v in r)]
        if len(rows) < 2:
            continue
        title = text(rows[0][0])
        key = title.split("|")[-1]
        columns = [text(c) for c in rows[1] if text(c)]
        out[key] = (ws.title, columns,
                    [dict(zip(columns, r)) for r in rows[2:]])
    wb.close()
    missing = [s for s in SHEETS if s not in out]
    # a file with no data rows is fine as long as the location sheet is there
    if LOC in missing:
        raise ValueError("no household rows / not a targeting export")
    return out


def load_ta(folder, problems):
    """Read every export in a TA folder into a list of household records."""
    records, meta = [], {}
    files = sorted(f for f in folder.rglob("*.xlsx") if not f.name.startswith("~$"))
    for path in files:
        try:
            book = read_export(path)
        except Exception as e:
            problems.append((path.name, str(e)))
            continue
        grouped = {s: defaultdict(list) for s in SHEETS}
        for s in SHEETS:
            if s not in book:
                continue
            title, columns, rows = book[s]
            known = meta.setdefault(s, (title, book[s][1][:]))
            known[1].extend(c for c in columns if c not in known[1])
            for row in rows:
                grouped[s][text(row.get("formCode"))].append(row)
        ext_col = col(book[LOC][1], "external_household_code")
        for form, loc_rows in grouped[LOC].items():
            for n, loc in enumerate(loc_rows):
                rec = {s: grouped[s].get(form, []) for s in SHEETS}
                rec[LOC] = [loc]
                rec.update(file=path.name, stamp=export_stamp(path), form=form,
                           device=path.name.split("_")[0],
                           ext=text(loc.get(ext_col)) or f"NOCODE:{path.name}:{form}:{n}")
                records.append(rec)
    return records, meta, len(files)


def signature(rec):
    """Everything about a household, ignoring form code and interview date."""
    out = []
    for s in (LOC, ROSTER, PAY):
        rows = {tuple(sorted((k, text(v).lower()) for k, v in r.items()
                             if k not in ("formCode", "memberCode") and text(v)))
                for r in rec[s]}
        out.append(tuple(sorted(rows)))
    return tuple(out)


def summary(rec):
    loc = rec[LOC][0]
    head = rec[ROSTER][0] if rec[ROSTER] else {}

    def get(row, suffix):
        return next((text(v) for k, v in row.items()
                     if k.split("|")[-1].endswith(suffix)), "")

    return [get(loc, "external_household_code"),
            f"{get(head, 'first_name')} {get(head, 'last_name_1')}".strip(),
            get(head, "national_id"), get(loc, "cell_phone"),
            get(loc, "geographic_location"), rec["form"], rec["file"]]


def dedupe(records):
    groups = defaultdict(list)
    for r in records:
        groups[r["ext"]].append(r)
    kept, review, repeats = [], [], 0
    for ext, group in groups.items():
        group.sort(key=lambda r: (r["stamp"], r["file"]))
        best = group[-1]
        kept.append(best)
        repeats += len(group) - 1
        if len({signature(r) for r in group}) > 1:
            names = {summary(r)[1].lower() for r in group}
            why = "DIFFERENT HEAD NAME" if len(names) > 1 else "details changed"
            # a different copy from the same day as the kept one: order is unsure
            same_day = any(r["stamp"][0] == best["stamp"][0]
                           and signature(r) != signature(best) for r in group)
            check = "SAME DAY - confirm which copy is correct" if same_day else ""
            for r in group:
                review.append([why, "KEPT" if r is best else "dropped"] + summary(r)
                              + [r["stamp"][0], r["stamp"][1], check])
    kept.sort(key=lambda r: r["ext"])
    return kept, review, repeats


def make_form_codes_unique(kept):
    """Two tablets can issue the same formCode; suffix those with the device id."""
    count = defaultdict(int)
    for r in kept:
        count[r["form"]] += 1
    used = set()
    for r in kept:
        new = r["form"]
        if count[new] > 1:
            new = f"{new}_{r['device'][:6]}"
        base, i = new, 2
        while new in used:
            new, i = f"{base}_{i}", i + 1
        used.add(new)
        r["new_form"] = new


FORM_HEADER = ["decision (type REMOVE)", "original_formCode", "formCode_in_this_file",
               "hint", "external_household_code", "head_name", "national_id",
               "cell_phone", "location", "source_file"]
PHONE_HEADER = ["external_household_code", "head_name", "formCode_in_this_file",
                "field", "number", "problem", "source_file"]


def duplicate_forms(kept):
    """Households in one TA that were given the same original formCode."""
    groups = defaultdict(list)
    for r in kept:
        groups[r["form"]].append(r)
    out = []
    for form, group in sorted(groups.items()):
        if len(group) < 2:
            continue
        infos = [summary(r) for r in group]
        for i, (r, a) in enumerate(zip(group, infos)):
            same = any(j != i and (a[1].lower() == b[1].lower() or a[3] == b[3])
                       for j, b in enumerate(infos))
            hint = ("POSSIBLE SAME HOUSEHOLD (name or phone matches)" if same
                    else "looks like different households")
            out.append(["", form, r["new_form"], hint] + a[:5] + [a[6]])
    return out


def phone_problem(number):
    if not number.isdigit():
        return "has spaces, letters or symbols"
    if len(number) != 10:
        return f"{len(number)} digits instead of 10"
    if not number.startswith(("08", "09")):
        return "does not start with 08 or 09"
    return ""


def phone_flags(kept):
    out = []
    for r in kept:
        info = summary(r)
        checks = [("cell phone", r[LOC][0], "cell_phone", "")]
        for row in r[PAY]:
            bank = next((text(v) for k, v in row.items()
                         if k.endswith("receiver_institution")), "")
            checks.append(("payment account", row, "receiver_bank_account", bank))
        for field, row, suffix, bank in checks:
            number = next((text(v) for k, v in row.items() if k.endswith(suffix)), "")
            problem = phone_problem(number)
            if not problem and "TNM" in bank.upper() and not number.startswith("08"):
                problem = "TNM Mpamba chosen but number is not 08"
            if not problem and "AIRTEL" in bank.upper() and not number.startswith("09"):
                problem = "Airtel Money chosen but number is not 09"
            if problem:
                out.append([info[0], info[1], r["new_form"], field, number,
                            problem, r["file"]])
    return out


def apply_decisions(folder):
    """Save *_clean.xlsx copies without the records marked REMOVE."""
    for path in sorted(folder.glob("*.xlsx")):
        if path.stem.endswith(("_clean", "summary")) or path.name.startswith("~$"):
            continue
        wb = load_workbook(path)
        if "Duplicate_formCodes" not in wb.sheetnames:
            continue
        remove = {text(r[2]) for r in wb["Duplicate_formCodes"].iter_rows(
                  min_row=2, values_only=True) if text(r[0]).upper() == "REMOVE"}
        if not remove:
            print(f"{path.name}: nothing marked REMOVE")
            continue
        for ws in wb.worksheets:
            header_row = 2 if "|" in text(ws["A1"].value) else 1
            names = [text(c.value) for c in ws[header_row]]
            key = next((k for k in ("formCode", "formCode_in_this_file")
                        if k in names), None)
            if not key or ws.title == "Duplicate_formCodes":
                continue
            for i in range(ws.max_row, header_row, -1):
                if text(ws.cell(i, names.index(key) + 1).value) in remove:
                    ws.delete_rows(i)
        wb.save(path.with_name(path.stem + "_clean.xlsx"))
        print(f"{path.name}: removed {len(remove)} household(s)")


def write_sheet(wb, title, rows, header_rows):
    ws = wb.create_sheet(title[:31])
    bold = Font(bold=True)

    def cell(v, header=False):
        c = WriteOnlyCell(ws, value=v)
        if isinstance(v, str):
            c.data_type = "s"  # never treat typed text as a formula
        if header:
            c.font = bold
        return c

    for i, row in enumerate(rows):
        ws.append([cell(v, i < header_rows) for v in row])


def write_ta(path, kept, meta, review):
    wb = Workbook(write_only=True)
    for s in SHEETS:
        if s not in meta:
            continue
        title, columns = meta[s]
        rows = [[f"{title}|{s}" if "|" not in title else f"{title.split('|')[0]}|{s}"],
                columns + ["source_file"]]
        for rec in kept:
            seen = set()
            for row in rec[s]:
                values = [rec["new_form"] if c == "formCode" else row.get(c)
                          for c in columns]
                if tuple(map(text, values)) in seen:
                    continue
                seen.add(tuple(map(text, values)))
                rows.append(values + [rec["file"]])
        write_sheet(wb, title, rows, 2)
    header = ["reason", "status", "external_household_code", "head_name",
              "national_id", "cell_phone", "location", "formCode", "source_file",
              "export_date", "export_time", "same_day_check"]
    write_sheet(wb, "Review", [header] + review, 1)
    write_sheet(wb, "Duplicate_formCodes", [FORM_HEADER] + duplicate_forms(kept), 1)
    write_sheet(wb, "Phone_flags", [PHONE_HEADER] + phone_flags(kept), 1)
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", type=Path, help="folder with one sub-folder per TA")
    ap.add_argument("-o", "--output", type=Path, default=Path("CONSOLIDATED"))
    ap.add_argument("-d", "--district", default="", help="prefix for output names")
    ap.add_argument("--apply", action="store_true",
                    help="input is the output folder; remove rows marked REMOVE")
    args = ap.parse_args()

    if not args.input.is_dir():
        sys.exit(f"Not a folder: {args.input}")
    if args.apply:
        apply_decisions(args.input)
        return
    ignored_dir_names = {".venv", "__pycache__", "venv", "env"}
    tas = sorted(p for p in args.input.iterdir()
                 if p.is_dir()
                 and p.name not in ignored_dir_names
                 and not p.name.startswith(".")
                 and p.resolve() != args.output.resolve())
    if not tas:
        sys.exit("No TA sub-folders found.")
    args.output.mkdir(parents=True, exist_ok=True)

    table = [["ta", "files", "rows_read", "households", "repeats_removed",
              "codes_to_review"]]
    problems = []
    for folder in tas:
        records, meta, nfiles = load_ta(folder, problems)
        if not records:
            print(f"{folder.name}: nothing to consolidate")
            continue
        kept, review, repeats = dedupe(records)
        make_form_codes_unique(kept)
        name = "_".join(x for x in (args.district, folder.name) if x).replace(" ", "_")
        write_ta(args.output / f"{name}.xlsx", kept, meta, review)
        flagged = len({r[2] for r in review})
        table.append([folder.name, nfiles, len(records), len(kept), repeats, flagged])
        print(f"{folder.name}: {nfiles} files, {len(records)} rows -> "
              f"{len(kept)} households ({repeats} repeats, {flagged} to review)")

    # the same household code under two TAs is left in both, but reported
    wb = Workbook(write_only=True)
    write_sheet(wb, "Summary", table, 1)
    where = defaultdict(set)
    for f in args.output.glob("*.xlsx"):
        if f.name.endswith("summary.xlsx"):
            continue
        if not any(f.stem.endswith(t.name.replace(" ", "_")) for t in tas):
            continue
        for row in read_export(f)[LOC][2]:
            where[text(row[col(list(row), "external_household_code")])].add(f.stem)
    cross = [[k, ", ".join(sorted(v))] for k, v in where.items() if len(v) > 1]
    write_sheet(wb, "In_two_TAs", [["external_household_code", "files"]] + cross, 1)
    write_sheet(wb, "Unread_files", [["file", "problem"]] + problems, 1)
    wb.save(args.output / f"{args.district + '_' if args.district else ''}summary.xlsx")
    if problems:
        print(f"WARNING: {len(problems)} file(s) could not be read; see summary.")


if __name__ == "__main__":
    main()

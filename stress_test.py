"""Build a stress folder and check the written rules still hold."""

from __future__ import annotations

import time
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from inventory_audit import main

ROOT = Path(__file__).resolve().parent
FOLDER = ROOT / "fixtures" / "stress"
AS_OF = date(2026, 3, 31)
BULK = 5000


def save(workbook: Workbook, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def build() -> None:
    if FOLDER.exists():
        for path in FOLDER.rglob("*"):
            if path.is_file():
                path.unlink()

    stock = Workbook()
    sheet = stock.active
    sheet.title = "On hand"
    sheet.append(["  SKU  ", "Warehouse", "Qty", "Stock Date", "Cost", "Extended Value", "Cost Center"])
    sheet.append(["ALIAS-1", "WH-A", "1,250", "31/03/2026", "AED 2.50", "3,125.00", "CC1"])
    sheet.append(["ALIAS-1", "wh-b", 10, datetime(2026, 3, 31), 2.5, 25, "CC2"])
    sheet.append(["PAREN-1", "WH-A", "(8)", AS_OF, 4, "(32.00)", "CC1"])
    sheet.append(["BADCOST-1", "WH-A", 3, AS_OF, "see note", None, "CC1"])
    sheet.append(["BADDATE-1", "WH-A", 1, "yesterday", 1, 1, "CC1"])
    sheet.append(["SAME-1", "WH-A", 2, AS_OF, 2.5, 5, "CC1"])
    sheet.append(["SAME-1", "WH-B", 2, AS_OF, "2.50", 5, "CC1"])
    sheet.append(["CENTER-1", "WH-A", 4, AS_OF, 4, 16, "not a cost"])
    sheet.append(["BOOL-1", "WH-A", True, AS_OF, 1, 1, "CC1"])
    sheet.append(["BLANKTYPE-1", "WH-A", 1, AS_OF, 1, 1, "CC1"])
    for _ in range(BULK):
        sheet.append(["BULK-1", "WH-Z", 1, AS_OF, 1, 1, "CC1"])
    save(stock, FOLDER / "aliases.xlsx")

    extra = Workbook()
    extra_sheet = extra.active
    extra_sheet.title = "Second stock"
    extra_sheet.append(["item", "location", "quantity on hand", "as-of date", "unit cost", "value"])
    extra_sheet.append(["ALIAS-1", "WH-A", 5, AS_OF, 2.5, 12.5])
    save(extra, FOLDER / "also_stock.xlsx")

    lead = Workbook()
    lead_sheet = lead.active
    lead_sheet.title = "After blanks"
    lead_sheet.append([None, None, None, None])
    lead_sheet.append([" ", " ", None, None])
    lead_sheet.append(["item", "location", "quantity on hand", "as-of date", "unit cost", "value"])
    lead_sheet.append(["LEADBLANK-1", "WH-A", -3, AS_OF, 2, -6])
    save(lead, FOLDER / "lead_blank.xlsx")

    moves = Workbook()
    move_sheet = moves.active
    move_sheet.title = "Activity"
    move_sheet.append(["Material", "Site", "Posting Date", "Movement", "Qty In", "Qty Out"])
    posted = date(2026, 3, 15)
    move_rows = [
        ("ALIAS-1", "wh-a", posted, "receipt", "1,250", None),
        ("ALIAS-1", "WH-B", "2026-03-04", "receipt", 10, 0),
        ("PAREN-1", "WH-A", posted, "issue", 0, 8),
        ("BADCOST-1", "WH-A", posted, "receipt", 3, 0),
        ("SAME-1", "WH-A", posted, "receipt", 2, 0),
        ("SAME-1", "WH-B", posted, "receipt", 2, 0),
        ("CENTER-1", "WH-A", posted, "receipt", 4, 0),
        ("BULK-1", "WH-Z", posted, "receipt", BULK, 0),
        ("BLANKTYPE-1", "WH-A", posted, None, 1, 0),
        ("ORPHAN-1", "WH-C", posted, "receipt", 6, 0),
        ("BADMOVE-1", "WH-A", posted, "receipt", "abc", 0),
        ("LEADBLANK-1", "WH-A", posted, "issue", 0, 3),
    ]
    for row in move_rows:
        move_sheet.append(list(row))
    plain = moves.create_sheet("No type column")
    plain.append(["item", "location", "date", "quantity in", "quantity out"])
    plain.append(["SKIP-1", "WH-A", date(2026, 3, 15), 9, 0])
    save(moves, FOLDER / "moves.xlsx")

    both = Workbook()
    both_sheet = both.active
    both_sheet.title = "Both"
    both_sheet.append(
        [
            "item",
            "location",
            "quantity on hand",
            "as-of date",
            "date",
            "movement type",
            "quantity in",
            "quantity out",
        ]
    )
    both_sheet.append(["AMBIG-1", "WH-A", -99, AS_OF, AS_OF, "receipt", 1, 0])
    save(both, FOLDER / "ambiguous.xlsx")

    title = Workbook()
    title_sheet = title.active
    title_sheet.title = "Titled"
    title_sheet.append(["Inventory listing"])
    title_sheet.append(["item", "location", "quantity on hand", "as-of date", "unit cost", "value"])
    title_sheet.append(["TITLE-1", "WH-A", -99, AS_OF, 1, -99])
    save(title, FOLDER / "title.xlsx")

    empty = Workbook()
    empty.active.title = "Blank"
    save(empty, FOLDER / "empty.xlsx")

    dupes = Workbook()
    dupe_sheet = dupes.active
    dupe_sheet.title = "Log"
    dupe_sheet.append(["note"])
    dupe_sheet.append(["same"])
    dupe_sheet.append(["same"])
    save(dupes, FOLDER / "duplicates.xlsx")

    (FOLDER / "corrupt.xlsx").write_bytes(b"this is not a workbook")
    nested = Workbook()
    nested_sheet = nested.active
    nested_sheet.append(["item", "location", "quantity on hand", "as-of date", "unit cost", "value"])
    nested_sheet.append(["NESTED-1", "WH-A", -1, AS_OF, 1, -1])
    save(nested, FOLDER / "nested" / "hidden.xlsx")

    locked = Workbook()
    locked_sheet = locked.active
    locked_sheet.append(["item", "location", "quantity on hand", "as-of date", "unit cost", "value"])
    locked_sheet.append(["LOCK-1", "WH-A", -1, AS_OF, 1, -1])
    save(locked, FOLDER / "~$skip.xlsx")


def rows(sheet) -> list[tuple]:
    return [tuple(row) for row in sheet.iter_rows(values_only=True)]


def check(path: Path, seconds: float) -> None:
    workbook = load_workbook(path, data_only=True)
    populations = rows(workbook["Populations"])
    flags = rows(workbook["Flags"])
    bridge = rows(workbook["Bridge"])
    not_run = rows(workbook["Not run"])
    other = rows(workbook["Other sheets"])
    flag_items = {row[4] for row in flags[1:]}
    problems = []

    def expect(condition: bool, message: str) -> None:
        if not condition:
            problems.append(message)

    by_name = {row[0]: row for row in populations if row[0]}
    expect(by_name["Stock lines"][1:4] == (5013, 2, 5011), f"stock population {by_name['Stock lines'][1:4]}")
    expect(by_name["Movement lines"][1:4] == (12, 1, 11), f"movement population {by_name['Movement lines'][1:4]}")
    expect(by_name["Negative quantity"][3:5] == (5011, 3), f"negative {by_name['Negative quantity']}")
    expect(by_name["Value equals quantity times unit cost"][2:5] == (1, 5010, 0), f"value {by_name['Value equals quantity times unit cost']}")
    expect(by_name["Movement with no stock row"][3:5] == (11, 1), f"orphan move {by_name['Movement with no stock row']}")
    expect(by_name["Stock row with no movement"][4] == 1, f"stock without move {by_name['Stock row with no movement']}")
    expect(by_name["Zero or unusable cost"][2:5] == (1, 5010, 0), f"cost {by_name['Zero or unusable cost']}")
    expect(by_name["More than one unit cost"][2:5] == (1, 5010, 0), f"multi {by_name['More than one unit cost']}")
    expect(flag_items == {"PAREN-1", "LEADBLANK-1", "ORPHAN-1", "TITLE-1"}, f"flags {sorted(flag_items)}")
    expect("NESTED-1" not in flag_items and "LOCK-1" not in flag_items and "AMBIG-1" not in flag_items, "excluded items were flagged")
    expect("BADCOST-1" not in flag_items, "unparseable cost was flagged")

    bridge_map = {(row[0], row[1]): row for row in bridge[1:]}
    expect(len(bridge_map) == 11, f"bridge pairs {len(bridge_map)}")
    alias = bridge_map[("ALIAS-1", "WH-A")]
    expect((alias[2], alias[3], alias[4], alias[5]) == (1255, 1250, 5, "unreconciled"), f"alias bridge {alias}")
    expect(bridge_map[("BULK-1", "WH-Z")][2:5] == (BULK, BULK, 0), f"bulk bridge {bridge_map[('BULK-1', 'WH-Z')]}")
    expect(all(row[5] == "unreconciled" for row in bridge[1:]), "a bridge row was not labelled unreconciled")

    missing = {(row[4], row[6]) for row in not_run[1:]}
    expect(("BADDATE-1", "as-of date") in missing, f"bad date missing from not run {missing}")
    expect(("BOOL-1", "quantity") in missing, f"boolean quantity missing from not run {missing}")
    expect(("BADMOVE-1", "quantity") in missing, f"bad movement quantity missing from not run {missing}")
    expect(all(row[4] != "BLANKTYPE-1" for row in not_run[1:]), "blank movement type was treated as not run")

    other_notes = {(row[0], row[1], row[2]) for row in other[1:]}
    expect(("ambiguous.xlsx", "Both", "Ambiguous: matches stock and movements.") in other_notes, f"ambiguous {other_notes}")
    expect(("title.xlsx", "Titled", "Not an inventory sheet.") not in other_notes, "title sheet was left unread")
    expect(("moves.xlsx", "No type column", "Not an inventory sheet.") in other_notes, "sheet without movement type was classified")
    expect(("empty.xlsx", "Blank", "Not an inventory sheet.") in other_notes, "empty sheet missing from profile")
    dupe = next(row for row in other[1:] if row[1] == "Log")
    expect(dupe[5] == 1, f"duplicate count {dupe[5]}")

    files = {(row[0], row[1]) for row in populations if row[1] in ("opened", "not opened")}
    expect(("corrupt.xlsx", "not opened") in files, f"corrupt file {files}")
    expect(all("hidden.xlsx" not in name and not str(name).startswith("~$") for name, _status in files), f"skipped files were opened {files}")
    expect(seconds < 30, f"run took {seconds:.1f}s")

    if problems:
        print("STRESS FAILED")
        for problem in problems:
            print(f"- {problem}")
        raise SystemExit(1)
    print(f"STRESS PASSED in {seconds:.1f}s")
    print(f"Workpaper {path}")
    print(f"Stock tested {by_name['Stock lines'][3]}, flags {len(flags) - 1}, bridge pairs {len(bridge_map)}")


def main_check() -> None:
    build()
    started = time.perf_counter()
    code = main([str(FOLDER)])
    seconds = time.perf_counter() - started
    if code != 0:
        raise SystemExit(code)
    check(FOLDER.parent / f"stress-{date.today().isoformat()}.xlsx", seconds)


if __name__ == "__main__":
    main_check()

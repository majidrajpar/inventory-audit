"""Run each written hypothesis in its own folder. Record whether the script broke."""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from inventory_audit import main

ROOT = Path(__file__).resolve().parent
BASE = ROOT / "fixtures" / "hypotheses"
AS_OF = date(2026, 3, 31)
STOCK = ["item", "location", "quantity on hand", "as-of date", "unit cost", "value"]
MOVE = ["item", "location", "date", "movement type", "quantity in", "quantity out"]


def workbook_with(path: Path, sheets: list[tuple]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    book = Workbook()
    first = True
    for name, headers, rows in sheets:
        sheet = book.active if first else book.create_sheet(name)
        first = False
        sheet.title = name
        if headers:
            sheet.append(headers)
        for row in rows:
            sheet.append(list(row))
    book.save(path)


def run(folder: Path) -> tuple[dict, str | None]:
    output = folder.parent / f"{folder.name}-out.xlsx"
    if output.exists():
        output.unlink()
    try:
        code = main([str(folder), "--output", str(output)])
    except Exception as exc:
        return {}, f"run stopped: {exc}"
    if code != 0:
        return {}, f"exit {code}"
    book = load_workbook(output, data_only=True)
    populations = [tuple(row) for row in book["Populations"].iter_rows(values_only=True)]
    flags = [tuple(row) for row in book["Flags"].iter_rows(values_only=True)]
    bridge = [tuple(row) for row in book["Bridge"].iter_rows(values_only=True)]
    not_run = [tuple(row) for row in book["Not run"].iter_rows(values_only=True)]
    other = [tuple(row) for row in book["Other sheets"].iter_rows(values_only=True)]
    return {
        "populations": populations,
        "flags": flags,
        "bridge": bridge,
        "not_run": not_run,
        "other": other,
        "output": output,
    }, None


def pop(result: dict, name: str):
    for row in result["populations"]:
        if row[0] == name:
            return row
    return None


def flag_items(result: dict) -> set:
    return {row[4] for row in result["flags"][1:] if row[4]}


def bridge_map(result: dict) -> dict:
    return {(row[0], row[1]): row for row in result["bridge"][1:]}


def files(result: dict) -> dict:
    found = {}
    for row in result["populations"]:
        if row[1] in ("opened", "not opened"):
            found[row[0]] = row
    return found


def build(folder: Path, number: int) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for child in folder.glob("*"):
        if child.is_file():
            child.unlink()

    def stock(name: str, headers, rows, filename="stock.xlsx"):
        workbook_with(folder / filename, [(name, headers, rows)])

    def pair(stock_rows, move_rows, stock_headers=None, move_headers=None):
        workbook_with(folder / "stock.xlsx", [("Stock", stock_headers or STOCK, stock_rows)])
        workbook_with(folder / "moves.xlsx", [("Moves", move_headers or MOVE, move_rows)])

    if number == 1:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        sheet.append(["Inventory listing"])
        sheet.append(STOCK)
        sheet.append(["NEG-1", "WH-A", -5, AS_OF, 2, -10])
        book.save(folder / "stock.xlsx")
    elif number == 2:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        sheet.append(STOCK)
        sheet.append(["code", "site", "pcs", None, None, None])
        sheet.append(["ROW-1", "WH-A", 4, AS_OF, 2, 8])
        book.save(folder / "stock.xlsx")
        workbook_with(folder / "moves.xlsx", [("Moves", MOVE, [("ROW-1", "WH-A", AS_OF, "receipt", 4, 0)])])
    elif number == 3:
        stock("Stock", ["item", "location", "quantity on hand", "as of date", "unit cost", "value"], [("A-1", "WH-A", 1, AS_OF, 1, 1)])
    elif number == 4:
        stock("Stock", ["item", "location", "on-hand", "as-of date", "unit cost", "value"], [("A-1", "WH-A", 1, AS_OF, 1, 1)])
    elif number == 5:
        stock("Stock", ["item no", "location", "quantity on hand", "as-of date", "unit cost", "value"], [("A-1", "WH-A", 1, AS_OF, 1, 1)])
    elif number == 6:
        book = Workbook()
        sheet = book.active
        sheet.append(["item\u200b", "location", "quantity on hand", "as-of date", "unit cost", "value"])
        sheet.append(["A-1", "WH-A", -5, AS_OF, 1, -5])
        book.save(folder / "stock.xlsx")
    elif number == 7:
        book = Workbook()
        sheet = book.active
        sheet["A1"] = CellRichText(TextBlock(InlineFont(), "item"))
        for column, value in enumerate(["location", "quantity on hand", "as-of date", "unit cost", "value"], start=2):
            sheet.cell(1, column, value)
        sheet.append(["A-1", "WH-A", 1, AS_OF, 1, 1])
        book.save(folder / "stock.xlsx")
        workbook_with(folder / "moves.xlsx", [("Moves", MOVE, [("A-1", "WH-A", AS_OF, "receipt", 1, 0)])])
    elif number == 8:
        stock(
            "Stock",
            ["item", "location", "quantity", "quantity on hand", "as-of date", "unit cost", "value"],
            [("A-1", "WH-A", "EA", 6, AS_OF, 2, 12)],
        )
    elif number == 9:
        workbook_with(
            folder / "moves.xlsx",
            [(
                "Moves",
                ["item", "location", "date", "posting date", "movement type", "quantity in", "quantity out"],
                [("A-1", "WH-A", "see stores", AS_OF, "receipt", 4, 0)],
            )],
        )
    elif number == 10:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        sheet.append(["item", None, "location", "quantity on hand", "as-of date", "unit cost", "value"])
        sheet.merge_cells("A1:B1")
        sheet.append(["LEFT", "RIGHT", "WH-A", 4, AS_OF, 2, 8])
        book.save(folder / "stock.xlsx")
    elif number == 11:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        sheet.merge_cells("A1:F1")
        sheet["A1"] = "Inventory listing"
        sheet.append(STOCK)
        sheet.append(["NEG-1", "WH-A", -5, AS_OF, 2, -10])
        book.save(folder / "stock.xlsx")
    elif number == 12:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        for column, value in enumerate(STOCK, start=3):
            sheet.cell(1, column, value)
        values = ["LEAD-1", "WH-A", 4, AS_OF, 2, 8]
        for column, value in enumerate(values, start=3):
            sheet.cell(2, column, value)
        book.save(folder / "stock.xlsx")
        workbook_with(folder / "moves.xlsx", [("Moves", MOVE, [("LEAD-1", "WH-A", AS_OF, "receipt", 4, 0)])])
    elif number == 13:
        rows = [["R1", "WH-A", 1, AS_OF, 1, 1]]
        rows.append(STOCK)
        rows.append(["R2", "WH-A", 1, AS_OF, 1, 1])
        stock("Stock", STOCK, rows)
    elif number == 14:
        pair(
            [["SKU-1", "WH-A", 4, AS_OF, 2, 8], ["Total", "WH-A", 4, AS_OF, 2, 8]],
            [["SKU-1", "WH-A", AS_OF, "receipt", 4, 0], ["Total", "WH-A", AS_OF, "receipt", 4, 0]],
        )
    elif number == 15:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        sheet.append(STOCK)
        sheet.append(["FORM-1", "WH-A", "=2+2", AS_OF, 2, "=4*2"])
        book.save(folder / "stock.xlsx")
    elif number == 16:
        stock("Stock", STOCK, [["SER-1", "WH-A", 4, 46112, 2, 8]])
    elif number == 17:
        stock("Stock", STOCK, [["TXT-1", "WH-A", 4, "31 March 2026", 2, 8]])
    elif number == 18:
        stock("Stock", STOCK, [["AMB-1", "WH-A", 4, "03/04/2026", 2, 8]])
        workbook_with(folder / "moves.xlsx", [("Moves", MOVE, [("AMB-1", "WH-A", AS_OF, "receipt", 4, 0)])])
    elif number == 19:
        stock("Stock", STOCK, [["YY-1", "WH-A", 4, "31/03/26", 2, 8]])
    elif number == 20:
        stock("Stock", STOCK, [["BAD-1", "WH-A", 4, "31/04/2026", 2, 8]])
    elif number == 21:
        stock("Stock", STOCK, [["UNI-1", "WH-A", "−5", AS_OF, 2, -10]])
    elif number == 22:
        pair([["EU-1", "WH-A", "1.250", AS_OF, 2, 2.5]], [["EU-1", "WH-A", AS_OF, "receipt", "1.250", 0]])
    elif number == 23:
        stock("Stock", STOCK, [["EU-2", "WH-A", 4, AS_OF, "2,50", 10]])
    elif number == 24:
        stock("Stock", STOCK, [["ACC-1", "WH-A", "(1,250)", AS_OF, 2, 2500]])
    elif number == 25:
        stock("Stock", STOCK, [["USD-1", "WH-A", 4, AS_OF, "2.50 USD", 10]])
    elif number == 26:
        left = 0.1 + 2.4
        right = 2.5
        pair(
            [["FLT-1", "WH-A", 1, AS_OF, left, left], ["FLT-1", "WH-B", 1, AS_OF, right, right]],
            [["FLT-1", "WH-A", AS_OF, "receipt", 1, 0], ["FLT-1", "WH-B", AS_OF, "receipt", 1, 0]],
        )
        (folder / "float_pair.txt").write_text(f"{left!r}\n{right!r}\n{Decimal(str(left))}\n{Decimal(str(right))}\n", encoding="utf-8")
    elif number == 27:
        stock("Stock", STOCK, [["HALF-1", "WH-A", 1, AS_OF, Decimal("1.005"), Decimal("1.01")]])
        workbook_with(folder / "moves.xlsx", [("Moves", MOVE, [("HALF-1", "WH-A", AS_OF, "receipt", 1, 0)])])
    elif number == 28:
        pair([[100, "WH-A", 4, AS_OF, 2, 8]], [[100.0, "WH-A", AS_OF, "receipt", 4, 0]])
    elif number == 29:
        pair([["00120", "WH-A", 4, AS_OF, 2, 8]], [["120", "WH-A", AS_OF, "receipt", 4, 0]])
    elif number == 30:
        pair([["straße", "WH-A", 4, AS_OF, 2, 8]], [["strasse", "WH-A", AS_OF, "receipt", 4, 0]])
    elif number == 31:
        pair([["SP-1", "WH A", 4, AS_OF, 2, 8]], [["SP-1", "WH  A", AS_OF, "receipt", 4, 0]])
    elif number == 32:
        workbook_with(
            folder / "march.xlsx",
            [("Stock", STOCK, [["DT-1", "WH-A", 4, date(2026, 3, 31), 2, 8]])],
        )
        workbook_with(
            folder / "december.xlsx",
            [("Stock", STOCK, [["DT-1", "WH-A", 6, date(2026, 12, 31), 2, 12]])],
        )
    elif number == 33:
        pair(
            [["NEG-2", "WH-A", 10, AS_OF, 2, 20], ["NEG-2", "WH-A", -4, AS_OF, 2, -8]],
            [["NEG-2", "WH-A", AS_OF, "receipt", 6, 0]],
        )
    elif number == 34:
        pair([["MOV-1", "WH-A", 10, AS_OF, 2, 20]], [["MOV-1", "WH-A", AS_OF, "receipt", -50, 0]])
    elif number == 35:
        pair(
            [["DUP-1", "WH-A", 4, AS_OF, 2, 8]],
            [["DUP-1", "WH-A", AS_OF, "receipt", 4, 0], ["DUP-1", "WH-A", AS_OF, "receipt", 4, 0]],
        )
    elif number == 36:
        workbook_with(
            folder / "both.xlsx",
            [(
                "Both",
                ["item", "location", "quantity on hand", "as-of date", "date", "movement type", "quantity in", "quantity out"],
                [["AMBIG-1", "WH-A", -99, AS_OF, AS_OF, "receipt", 1, 0]],
            )],
        )
    elif number == 37:
        book = Workbook()
        visible = book.active
        visible.title = "Cover"
        visible.append(["note"])
        hidden = book.create_sheet("Secret")
        hidden.append(STOCK)
        hidden.append(["HIDE-1", "WH-A", -5, AS_OF, 1, -5])
        hidden.sheet_state = "veryHidden"
        book.save(folder / "hidden.xlsx")
    elif number == 38:
        book = Workbook()
        sheet = book.active
        sheet.title = "Stock"
        sheet.append(STOCK)
        sheet.append(["CHART-1", "WH-A", -5, AS_OF, 1, -5])
        book.create_chartsheet("Chart")
        book.save(folder / "chart.xlsx")
    elif number == 39:
        (folder / "secret.xlsx").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1encrypted-placeholder")
    elif number == 40:
        stock("Stock", STOCK, [["MACRO-1", "WH-A", -5, AS_OF, 1, -5]], filename="book.xlsm")
    elif number == 41:
        nested = folder / "child"
        nested.mkdir(exist_ok=True)
        workbook_with(nested / "hidden.xlsx", [("Stock", STOCK, [["NEST-1", "WH-A", -5, AS_OF, 1, -5]])])
        workbook_with(folder / "cover.xlsx", [("Cover", ["note"], [["folder only"]])])
    elif number == 42:
        stock("Stock", STOCK, [["ONCE-1", "WH-A", 4, AS_OF, 2, 8]])
    elif number == 43:
        rows = [["OK", "WH-A", 1, AS_OF, 1, 1] for _ in range(7)]
        rows.append(["BAD", "WH-A", -1, AS_OF, 1, -1])
        stock("Stock", STOCK, rows)
    elif number == 44:
        huge = 2**53 + 3
        stock("Stock", STOCK, [["BIG-1", "WH-A", huge, AS_OF, 1, huge]])
        (folder / "intended.txt").write_text(str(huge), encoding="utf-8")
    elif number == 45:
        book = Workbook()
        sheet = book.active
        sheet.title = "Log"
        sheet.append(["note", "side"])
        sheet.append(["same", "x"])
        sheet.append(["same", "x"])
        sheet.append(["other", None])
        book.save(folder / "notes.xlsx")


def judge(number: int, result: dict, error: str | None, folder: Path) -> tuple[str, str]:
    if error:
        if number == 38:
            return "broke", error
        if number == 39 and error:
            return "broke", error
        return "broke", error

    items = flag_items(result)
    tested_items = set()
    not_run_items = {row[4] for row in result["not_run"][1:]}
    stock_pop = pop(result, "Stock lines")
    move_pop = pop(result, "Movement lines")
    other_notes = {(row[0], row[1], row[2]) for row in result["other"][1:]}
    opened = files(result)

    if number == 1:
        broken = "NEG-1" not in items
        return ("broke", "negative under the title was not flagged") if broken else ("held", "negative was flagged")
    if number == 2:
        unit_row_tested = stock_pop[3] != 1
        below_missing = stock_pop[1] < 2
        broken = unit_row_tested or below_missing
        return ("broke", f"stock population {stock_pop[1:4]}") if broken else ("held", "unit row not tested; data row tested")
    if number in (3, 4, 5, 6):
        broken = stock_pop is not None and stock_pop[1] not in (None, 0, "")
        return ("broke", "sheet was classified as stock") if broken else ("held", "sheet was not classified as stock")
    if number == 7:
        broken = stock_pop is None or stock_pop[3] != 1
        return ("broke", f"stock population {None if stock_pop is None else stock_pop[1:4]}") if broken else ("held", "rich-text header classified")
    if number == 8:
        broken = stock_pop is None or stock_pop[3] != 1 or "A-1" in not_run_items
        detail = "not classified" if stock_pop is None else f"tested {stock_pop[3]}, not run {not_run_items}"
        return ("broke", detail) if broken else ("held", "quantity on hand was read")
    if number == 9:
        broken = move_pop is None or move_pop[2] == move_pop[1]
        return ("broke", f"movements {None if move_pop is None else move_pop[1:4]}") if broken else ("held", "posting date was read")
    if number == 10:
        broken = "RIGHT" in not_run_items or (stock_pop is not None and stock_pop[3] == 0)
        return ("broke", f"not run {not_run_items}") if broken else ("held", "both sides of the merge were read")
    if number == 11:
        broken = "NEG-1" not in items
        return ("broke", "merged title hid the negative quantity") if broken else ("held", "negative was flagged")
    if number == 12:
        broken = stock_pop is None or stock_pop[3] != 1 or "LEAD-1" not in {row[0] for row in result["bridge"][1:]}
        return ("broke", f"stock {None if stock_pop is None else stock_pop[1:4]}") if broken else ("held", "table at column C was read")
    if number == 13:
        header_tested = stock_pop[3] != 2
        return ("broke", f"stock {stock_pop[1:4]}") if header_tested else ("held", "repeated header not tested; both data rows kept")
    if number == 14:
        broken = "Total" not in items and "Total" not in not_run_items
        return ("broke", "Total was tested as a clean item") if broken else ("held", "Total was flagged or not run")
    if number == 15:
        broken = stock_pop is not None and stock_pop[3] == 1
        flagged_zero = "FORM-1" in items
        return ("broke", "formula with no cache was a clean tested line" if not flagged_zero else "formula was treated as a real zero") if broken or flagged_zero else ("held", f"not run {not_run_items}")
    if number in (16, 17, 19, 20):
        name = {16: "SER-1", 17: "TXT-1", 19: "YY-1", 20: "BAD-1"}[number]
        broken = stock_pop is not None and stock_pop[3] == 1
        return ("broke", f"{name} was tested") if broken else ("held", f"{name} was not tested")
    if number == 18:
        text = " ".join(
            str(cell)
            for row in result["populations"] + result["flags"] + result["bridge"] + result["not_run"]
            for cell in row
        )
        broken = "03/04/2026" not in text and "3 April" not in text and "4 March" not in text
        return ("broke", "workpaper does not say which calendar was used") if broken else ("held", "calendar is named")
    if number == 21:
        broken = "UNI-1" not in items
        return ("broke", f"unicode minus was not a negative flag; not run {not_run_items}") if broken else ("held", "unicode minus flagged")
    if number == 22:
        line = bridge_map(result).get(("EU-1", "WH-A"))
        broken = line is not None and line[2] == 1.25
        return ("broke", f"bridge quantity {None if line is None else line[2]}") if broken else ("held", f"bridge {line}")
    if number == 23:
        value_flags = [row for row in result["flags"][1:] if row[3] and "Value" in str(row[3])]
        used_as_250 = any("1000" in str(row[6]) for row in value_flags)
        return ("broke", f"read as 250: {value_flags}") if used_as_250 else ("held", "2,50 was not read as 250")
    if number == 24:
        broken = "ACC-1" in items and any("Negative" in str(row[3]) for row in result["flags"][1:])
        return ("broke", "accounting thousands was flagged as negative") if broken else ("held", "not flagged as negative")
    if number == 25:
        cost = pop(result, "Zero or unusable cost")
        value = pop(result, "Value equals quantity times unit cost")
        flagged = any(row[4] == "USD-1" and row[3] and "cost" in str(row[3]).lower() for row in result["flags"][1:])
        parsed = value is not None and value[3] == 1 and value[4] == 0
        broken = flagged or parsed
        return ("broke", f"cost row {cost}; value row {value}") if broken else ("held", f"cost test not run {None if cost is None else cost[2]}")
    if number == 26:
        broken = any(row[4] == "FLT-1" and "unit cost" in str(row[3]).lower() or (row[4] == "FLT-1" and "More than one" in str(row[3])) for row in result["flags"][1:])
        return ("broke", "equal displayed costs were flagged") if broken else ("held", "no more-than-one-cost flag")
    if number == 27:
        text = " ".join(str(cell) for row in result["populations"] for cell in row).lower()
        flagged = any(row[4] == "HALF-1" for row in result["flags"][1:])
        broken = "half up" not in text
        return ("broke", "cent rule is not stated") if broken else ("held", f"half up stated; flagged {flagged}")
    if number == 28:
        orphan = any(row[4] in (100, 100.0, "100", "100.0") and "no stock" in str(row[3]).lower() for row in result["flags"][1:])
        return ("broke", "100 and 100.0 did not match") if orphan else ("held", "the two items matched")
    if number == 29:
        orphan = any("120" in str(row[4]) and "no stock" in str(row[3]).lower() for row in result["flags"][1:])
        return ("broke", "leading zeros were ignored and the movement found a stock row") if not orphan else ("held", "00120 and 120 stayed apart")
    if number == 30:
        orphan = any("strasse" in str(row[4]).lower() or "straße" in str(row[4]).lower() for row in result["flags"][1:] if row[3] and "no stock" in str(row[3]).lower())
        return ("broke", "casefold joined straße and strasse") if not orphan else ("held", "the two spellings stayed apart")
    if number == 31:
        line = bridge_map(result).get(("SP-1", "WH A"))
        joined = line is not None and line[3] not in (0, None) and "no stock" not in str(items)
        no_movement_flag = any(row[4] == "SP-1" and "no movement" in str(row[3]).lower() for row in result["flags"][1:])
        no_stock_flag = any(row[4] == "SP-1" and "no stock" in str(row[3]).lower() for row in result["flags"][1:])
        broken = not no_movement_flag and not no_stock_flag
        return ("broke", "internal spaces matched") if broken else ("held", "WH A and WH  A stayed apart")
    if number == 32:
        lines = [row for row in result["bridge"][1:] if row[0] == "DT-1"]
        broken = len(lines) == 1 and lines[0][2] == 10
        return ("broke", f"bridge {lines}") if broken else ("held", f"bridge {lines}")
    if number == 33:
        line = bridge_map(result).get(("NEG-2", "WH-A"))
        own_flag = "NEG-2" in items
        broken = line is not None and line[2] == 6 and not own_flag
        return ("broke", f"bridge {line}; flag {own_flag}") if broken else ("held", f"bridge {line}; negative flagged {own_flag}")
    if number == 34:
        line = bridge_map(result).get(("MOV-1", "WH-A"))
        named = any("negative" in str(row[3]).lower() and row[0] and "moves" in str(row[0]).lower() for row in result["flags"][1:])
        broken = line is not None and line[3] == -50 and not named
        return ("broke", f"bridge net {None if line is None else line[3]} with no negative-movement flag") if broken else ("held", "negative movement was named")
    if number == 35:
        line = bridge_map(result).get(("DUP-1", "WH-A"))
        named = any("duplicate" in str(row[3]).lower() for row in result["flags"][1:])
        broken = line is not None and line[3] == 8 and not named
        return ("broke", "duplicate receipt doubled the bridge") if broken else ("held", f"bridge {line}")
    if number == 36:
        named = any(note[2] and "Ambiguous" in str(note[2]) for note in other_notes)
        broken = "AMBIG-1" not in items and not named
        return ("broke", "ambiguous negative line was neither flagged nor named") if broken else ("held", "named as ambiguous" if named else "flagged")
    if number == 37:
        file_row = opened.get("hidden.xlsx")
        count = "" if file_row is None else str(file_row[2])
        broken = "HIDE-1" not in items and "2 sheet" not in count
        return ("broke", f"file detail {count}; flags {items}") if broken else ("held", f"file detail {count}; flags {items}")
    if number == 38:
        broken = "CHART-1" not in items
        return ("broke", "chart workbook did not flag the stock line") if broken else ("held", "stock sheet was tested")
    if number == 39:
        file_row = opened.get("secret.xlsx")
        broken = file_row is None or file_row[1] != "not opened"
        return ("broke", f"file row {file_row}") if broken else ("held", "listed as not opened")
    if number == 40:
        broken = "book.xlsm" not in opened and "MACRO-1" not in items
        return ("broke", "xlsm file absent from Populations") if broken else ("held", f"opened {opened}")
    if number == 41:
        broken = "NEST-1" in items
        return ("broke", "child-folder line was flagged") if broken else ("held", "child folder was not read")
    if number == 43:
        rate = pop(result, "Negative quantity")
        shown = "" if rate is None else str(rate[5])
        broken = shown in ("12%", "13%")
        return ("broke", f"rate shown as {shown}") if broken else ("held", f"rate shown as {shown}")
    if number == 44:
        line = bridge_map(result).get(("BIG-1", "WH-A"))
        source = load_workbook(folder / "stock.xlsx", data_only=True).active["C2"].value
        shown = None if line is None else line[2]
        broken = shown != source
        return ("broke", f"bridge {shown}; sheet {source}") if broken else ("held", f"bridge {shown} matches the sheet")
    if number == 45:
        log = next(row for row in result["other"][1:] if row[1] == "Log")
        blank = str(log[6])
        rounded = "33%" in blank or "67%" in blank
        broken = log[5] != 1 or rounded
        return ("broke", f"duplicates {log[5]}; blanks {blank}") if broken else ("held", f"duplicates {log[5]}; blanks {blank}")
    return ("broke", "no judge")


def judge_repeat(folder: Path) -> tuple[str, str]:
    first, error = run(folder)
    if error:
        return "broke", error
    before = pop(first, "Stock lines")[1]
    output = folder / "again.xlsx"
    code = main([str(folder), "--output", str(output)])
    if code != 0:
        return "broke", f"second run exit {code}"
    second, error = run(folder)
    if error:
        return "broke", error
    after = pop(second, "Stock lines")[1]
    broken = before != after
    return ("broke", f"received changed from {before} to {after}") if broken else ("held", f"received stayed {before}")


def main_run() -> None:
    results = []
    for number in range(1, 46):
        folder = BASE / f"h{number:02d}"
        try:
            build(folder, number)
        except Exception as exc:
            results.append((number, "broke", f"fixture was not built: {exc}"))
            print(f"H{number:02d} broke: fixture was not built: {exc}")
            continue
        if number == 42:
            status, detail = judge_repeat(folder)
        else:
            result, error = run(folder)
            status, detail = judge(number, result, error, folder)
        results.append((number, status, detail))
        print(f"H{number:02d} {status}: {detail}")
    broke = [row for row in results if row[1] == "broke"]
    print(f"BROKE {len(broke)} of {len(results)}")
    out = ROOT / "hypothesis-results.md"
    lines = ["# Hypothesis results", "", f"Broke {len(broke)} of {len(results)}.", ""]
    for number, status, detail in results:
        lines.append(f"{number}. **{status}.** {detail}")
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main_run()

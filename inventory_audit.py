"""Inventory audit over a folder of workbooks.

Rules are fixed in this file. A sheet is stock or movements only when the
required headers match the alias lists. A flag is a review item.
"""

from __future__ import annotations

import argparse
import calendar
import io
import re
import sys
import zipfile
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins

STOCK_ALIASES = {
    "item": ("item", "sku", "material", "item code"),
    "location": ("location", "warehouse", "site"),
    "quantity": ("quantity", "qty", "on hand", "quantity on hand"),
    "as_of": ("as of", "as-of date", "stock date"),
    "unit_cost": ("unit cost", "cost"),
    "value": ("value", "extended value"),
}
MOVEMENT_ALIASES = {
    "item": ("item", "sku", "material", "item code"),
    "location": ("location", "warehouse", "site"),
    "date": ("date", "movement date", "posting date"),
    "movement_type": ("movement type", "movement"),
    "quantity_in": ("quantity in", "qty in"),
    "quantity_out": ("quantity out", "qty out"),
}
STOCK_REQUIRED = ("item", "location", "quantity", "as_of")
MOVEMENT_REQUIRED = (
    "item",
    "location",
    "date",
    "movement_type",
    "quantity_in",
    "quantity_out",
)

TOTAL_ITEMS = {"total", "totals", "grand total", "grand totals"}
VALUE_RULE = "Rounded to the cent, half up."
CENT = Decimal("0.01")

OUTSIDE_SCOPE = (
    ("Count attendance", "Not run. The folder has no count sheet."),
    ("Ledger tie-out", "Not run. The folder has no ledger total."),
    ("Net realizable value", "Not run. The folder has no selling price."),
    ("Cutoff", "Not run. The folder has no receiving or shipping document."),
)


def norm_header(value) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def alias_map(aliases: dict[str, tuple[str, ...]]) -> dict[str, str]:
    return {alias: field for field, names in aliases.items() for alias in names}


def classify_headers(headers: list[str]) -> str | None:
    stock_fields = {alias_map(STOCK_ALIASES).get(h) for h in headers}
    move_fields = {alias_map(MOVEMENT_ALIASES).get(h) for h in headers}
    stock_fields.discard(None)
    move_fields.discard(None)
    is_stock = all(field in stock_fields for field in STOCK_REQUIRED)
    is_move = all(field in move_fields for field in MOVEMENT_REQUIRED)
    if is_stock and is_move:
        return "ambiguous"
    if is_stock:
        return "stock"
    if is_move:
        return "movements"
    return None


def field_index(headers: list[str], aliases: dict[str, tuple[str, ...]]) -> dict[str, int]:
    """The longer alias wins, so quantity on hand is kept ahead of quantity."""
    lookup = alias_map(aliases)
    options: dict[str, list[tuple[int, str]]] = defaultdict(list)
    for index, header in enumerate(headers):
        field = lookup.get(header)
        if field:
            options[field].append((index, header))
    found: dict[str, int] = {}
    for field, choices in options.items():
        index, _header = max(choices, key=lambda choice: (len(choice[1]), -choice[0]))
        found[field] = index
    return found


def cell(row: tuple, index: int | None):
    if index is None or index >= len(row):
        return None
    return row[index]


def is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def parse_decimal(value) -> tuple[Decimal | None, str]:
    """Return (number, status) where status is ok, blank, or bad."""
    if is_blank(value):
        return None, "blank"
    if isinstance(value, bool):
        return None, "bad"
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value)), "ok"
    text = str(value).strip()
    text = text.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    text = text.replace("\u00a0", "").replace(" ", "")
    for sign in ("$", "€", "£", "AED"):
        text = text.replace(sign, "")
    if text.startswith("(") and text.endswith(")"):
        inner = text[1:-1]
        if re.fullmatch(r"\d{1,3}(,\d{3})+", inner):
            return None, "bad"
        text = "-" + inner
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        if re.fullmatch(r"-?\d{1,3}(,\d{3})+", text):
            text = text.replace(",", "")
        elif re.fullmatch(r"-?\d+,\d{1,2}", text):
            text = text.replace(",", ".")
        else:
            return None, "bad"
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+", text):
        return None, "bad"
    try:
        return Decimal(text), "ok"
    except InvalidOperation:
        return None, "bad"


def date_words(value: date) -> str:
    return f"{value.day} {value.strftime('%B')} {value.year}"


def parse_date(value, field_name: str = "date") -> tuple[date | None, str, str]:
    if is_blank(value):
        return None, "blank", field_name
    if isinstance(value, datetime):
        return value.date(), "ok", ""
    if isinstance(value, date):
        return value, "ok", ""
    text = str(value).strip()
    found: list[date] = []
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y"):
        try:
            found.append(datetime.strptime(text, fmt).date())
        except ValueError:
            continue
    unique = sorted(set(found))
    if len(unique) == 1:
        return unique[0], "ok", ""
    if len(unique) > 1:
        words = " and ".join(date_words(item) for item in unique)
        return None, "ambiguous", f"{field_name} is ambiguous between {words}"
    return None, "bad", field_name


def money_equal(quantity: Decimal, unit_cost: Decimal, value: Decimal) -> bool:
    extended = (quantity * unit_cost).quantize(CENT, rounding=ROUND_HALF_UP)
    return extended == value.quantize(CENT, rounding=ROUND_HALF_UP)


def guess_type(values: list) -> str:
    present = [value for value in values if not is_blank(value)]
    if not present:
        return "blank"
    if all(parse_date(value)[1] == "ok" for value in present):
        return "date"
    if all(parse_decimal(value)[1] == "ok" for value in present):
        return "number"
    return "text"


def first_header(rows: list[tuple]) -> tuple[int, list[str]] | None:
    for index, row in enumerate(rows):
        headers = [norm_header(value) for value in row]
        if any(headers):
            return index, headers
    return None


def header_for(rows: list[tuple]) -> tuple[int, list[str]] | None:
    """Use the first row that matches an inventory layout. A title above it is skipped."""
    checked = 0
    for index, row in enumerate(rows):
        headers = [norm_header(value) for value in row]
        if not any(headers):
            continue
        checked += 1
        if classify_headers(headers):
            return index, headers
        if checked >= 25:
            break
    return first_header(rows)


def without_chartsheets(path: Path) -> io.BytesIO:
    """Drop chart sheets so a worksheet in the same file can still be read."""
    relation_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    office_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    content_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    with zipfile.ZipFile(path) as source:
        rels = ET.fromstring(source.read("xl/_rels/workbook.xml.rels"))
        chart_ids = []
        for rel in list(rels):
            if rel.get("Type", "").endswith("/chartsheet"):
                chart_ids.append(rel.get("Id"))
                rels.remove(rel)
        workbook = ET.fromstring(source.read("xl/workbook.xml"))
        sheets = workbook.find(f"{{{main_ns}}}sheets")
        if sheets is not None:
            for sheet in list(sheets):
                if sheet.attrib.get(f"{{{office_rel}}}id") in chart_ids:
                    sheets.remove(sheet)
        content = ET.fromstring(source.read("[Content_Types].xml"))
        for child in list(content):
            part = child.get("PartName", "")
            if "chartsheet" in part or "chartsheet" in child.get("ContentType", ""):
                content.remove(child)
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                if info.filename.startswith("xl/chartsheets/"):
                    continue
                data = source.read(info.filename)
                if info.filename == "xl/_rels/workbook.xml.rels":
                    data = ET.tostring(rels, encoding="utf-8", xml_declaration=True)
                elif info.filename == "xl/workbook.xml":
                    data = ET.tostring(workbook, encoding="utf-8", xml_declaration=True)
                elif info.filename == "[Content_Types].xml":
                    data = ET.tostring(content, encoding="utf-8", xml_declaration=True)
                target.writestr(info.filename, data)
    buffer.seek(0)
    return buffer


def workbook_sheets(path: Path) -> list[tuple[str, list[tuple]]]:
    """Open a workbook. A chart sheet does not drop the worksheets in the same file."""
    last_error: Exception | None = None
    sources: list[Path | io.BytesIO] = [path]
    try:
        sources.append(without_chartsheets(path))
    except Exception:
        pass
    for source in sources:
        for read_only in (True, False):
            book = None
            try:
                book = load_workbook(source, data_only=True, read_only=read_only)
                sheets: list[tuple[str, list[tuple]]] = []
                targets = book.worksheets if not read_only else [book[name] for name in book.sheetnames]
                for sheet in targets:
                    if type(sheet).__name__ == "Chartsheet":
                        continue
                    rows = [tuple(row) for row in sheet.iter_rows(values_only=True)]
                    sheets.append((sheet.title, rows))
                return sheets
            except Exception as exc:
                last_error = exc
            finally:
                if book is not None:
                    book.close()
                if hasattr(source, "seek"):
                    source.seek(0)
    raise last_error if last_error else OSError(f"cannot open {path.name}")


def profile_sheet(file_name: str, sheet_name: str, rows: list[tuple], note: str) -> dict:
    header = first_header(rows)
    if header is None:
        return {
            "file": file_name,
            "sheet": sheet_name,
            "note": note,
            "columns": "",
            "data_rows": 0,
            "duplicate_rows": 0,
            "blank_rates": "",
            "guessed_types": "",
        }
    header_index, headers = header
    data = [row for row in rows[header_index + 1 :] if any(not is_blank(value) for value in row)]
    width = len(headers)
    padded = [tuple(row) + (None,) * (width - len(row)) for row in data]
    seen: dict[tuple, int] = defaultdict(int)
    for row in padded:
        seen[tuple(row[:width])] += 1
    duplicates = sum(count - 1 for count in seen.values() if count > 1)
    names = [name or f"column {i + 1}" for i, name in enumerate(headers)]
    blank_bits = []
    type_bits = []
    for index, name in enumerate(names):
        column = [row[index] if index < len(row) else None for row in padded]
        blanks = sum(1 for value in column if is_blank(value))
        blank_bits.append(f"{name}: {blanks}/{len(column)}" if column else f"{name}: 0/0")
        type_bits.append(f"{name}: {guess_type(column)}")
    return {
        "file": file_name,
        "sheet": sheet_name,
        "note": note,
        "columns": ", ".join(names),
        "data_rows": len(padded),
        "duplicate_rows": duplicates,
        "blank_rates": "; ".join(blank_bits),
        "guessed_types": "; ".join(type_bits),
    }


def folder_workbooks(folder: Path) -> list[Path]:
    return sorted(
        {*folder.glob("*.xlsx"), *folder.glob("*.xlsm")},
        key=lambda item: item.name.lower(),
    )


def load_folder(folder: Path, maps: dict | None = None) -> dict:
    return load_workbooks(folder_workbooks(folder), maps)


def load_workbooks(paths: list[Path], maps: dict | None = None) -> dict:
    stock_lines = []
    movement_lines = []
    profiles = []
    files = []
    for path in paths:
        if path.name.startswith("~$"):
            continue
        try:
            sheets = workbook_sheets(path)
        except Exception as exc:  # a workbook that will not open stays out of both populations
            files.append({"file": path.name, "status": "not opened", "detail": str(exc)})
            continue
        files.append({"file": path.name, "status": "opened", "detail": f"{len(sheets)} sheet(s)"})
        file_map = (maps or {}).get(path.name, {})
        for name, rows in sheets:
            sheet_map = file_map.get(name)
            if sheet_map:
                place_mapped_sheet(
                    path.name, name, rows, sheet_map, stock_lines, movement_lines, profiles
                )
                continue
            header = header_for(rows)
            names = set(header[1]) if header else set()
            if "movement net" in names and "label" in names:
                header = None
            kind = None if header is None else classify_headers(header[1])
            if kind == "stock":
                stock_lines.extend(read_stock(path.name, name, rows, header))
            elif kind == "movements":
                movement_lines.extend(read_movements(path.name, name, rows, header))
            else:
                note = "Ambiguous: matches stock and movements." if kind == "ambiguous" else "Not an inventory sheet."
                profiles.append(profile_sheet(path.name, name, rows, note))
    return {
        "files": files,
        "stock": stock_lines,
        "movements": movement_lines,
        "profiles": profiles,
    }


def mapped_index(columns: dict) -> dict[str, int]:
    index: dict[str, int] = {}
    seen: dict[int, str] = {}
    for field, raw in columns.items():
        if raw is None or raw == "":
            continue
        column = int(raw)
        if column in seen:
            raise ValueError(f"{field} and {seen[column]} use the same column")
        seen[column] = field
        index[field] = column
    return index


def place_mapped_sheet(file_name, sheet_name, rows, sheet_map, stock_lines, movement_lines, profiles) -> None:
    kind = sheet_map.get("kind") or "ignore"
    if kind == "ignore":
        profiles.append(profile_sheet(file_name, sheet_name, rows, "Left out by the column map."))
        return
    header_row = int(sheet_map.get("header_row") or 1)
    header_index = header_row - 1
    if header_index < 0 or header_index >= len(rows):
        profiles.append(profile_sheet(file_name, sheet_name, rows, "The mapped header row is not on the sheet."))
        return
    headers = [norm_header(value) for value in rows[header_index]]
    try:
        index = mapped_index(sheet_map.get("columns") or {})
    except ValueError as exc:
        profiles.append(profile_sheet(file_name, sheet_name, rows, str(exc)))
        return
    required = STOCK_REQUIRED if kind == "stock" else MOVEMENT_REQUIRED
    missing = [field for field in required if field not in index]
    if missing or kind not in ("stock", "movements"):
        note = "Mapped fields are missing: " + ", ".join(missing) if missing else "The sheet role is not stock or movements."
        profiles.append(profile_sheet(file_name, sheet_name, rows, note))
        return
    header = (header_index, headers)
    if kind == "stock":
        stock_lines.extend(read_stock(file_name, sheet_name, rows, header, index))
    else:
        movement_lines.extend(read_movements(file_name, sheet_name, rows, header, index))


def cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return str(value)


def preview_workbook(path: Path) -> dict:
    sheets_out = []
    for name, rows in workbook_sheets(path):
        shown = []
        for row in rows[:30]:
            shown.append([cell_text(value) for value in row[:24]])
        header = header_for(rows)
        names = set(header[1]) if header else set()
        if "movement net" in names and "label" in names:
            header = None
        kind = None if header is None else classify_headers(header[1])
        suggested_row = (header[0] + 1) if header else 1
        suggested_columns: dict[str, int] = {}
        if header and kind in ("stock", "movements"):
            aliases = STOCK_ALIASES if kind == "stock" else MOVEMENT_ALIASES
            suggested_columns = field_index(header[1], aliases)
        sheets_out.append(
            {
                "name": name,
                "suggested_kind": kind or "ignore",
                "suggested_header_row": suggested_row,
                "suggested_columns": suggested_columns,
                "rows": shown,
            }
        )
    return {"name": path.name, "sheets": sheets_out}


def read_stock(file_name: str, sheet_name: str, rows: list[tuple], header, column_index: dict | None = None) -> list[dict]:
    header_index, headers = header
    index = column_index if column_index is not None else field_index(headers, STOCK_ALIASES)
    lines = []
    for row_number, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
        if all(is_blank(value) for value in row):
            continue
        quantity, quantity_status = parse_decimal(cell(row, index.get("quantity")))
        as_of, as_of_status, as_of_detail = parse_date(cell(row, index.get("as_of")), "as-of date")
        unit_cost, cost_status = parse_decimal(cell(row, index.get("unit_cost")))
        value, value_status = parse_decimal(cell(row, index.get("value")))
        item = cell(row, index.get("item"))
        location = cell(row, index.get("location"))
        item_text = "" if is_blank(item) else str(item).strip()
        reasons = []
        if item_text.lower() in TOTAL_ITEMS:
            reasons.append("totals row")
        if is_blank(item):
            reasons.append("item")
        if is_blank(location):
            reasons.append("location")
        if quantity_status != "ok":
            reasons.append("quantity")
        if as_of_status == "ambiguous":
            reasons.append(as_of_detail)
        elif as_of_status != "ok":
            reasons.append("as-of date")
        lines.append(
            {
                "file": file_name,
                "sheet": sheet_name,
                "row": row_number,
                "item": item_text,
                "location": "" if is_blank(location) else str(location).strip(),
                "quantity": quantity,
                "as_of": as_of,
                "unit_cost": unit_cost,
                "cost_status": cost_status,
                "value": value,
                "value_status": value_status,
                "run": not reasons,
                "reasons": reasons,
            }
        )
    return lines


def read_movements(
    file_name: str, sheet_name: str, rows: list[tuple], header, column_index: dict | None = None
) -> list[dict]:
    header_index, headers = header
    index = column_index if column_index is not None else field_index(headers, MOVEMENT_ALIASES)
    lines = []
    for row_number, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
        if all(is_blank(value) for value in row):
            continue
        quantity_in, in_status = parse_decimal(cell(row, index.get("quantity_in")))
        quantity_out, out_status = parse_decimal(cell(row, index.get("quantity_out")))
        moved_on, date_status, date_detail = parse_date(cell(row, index.get("date")), "date")
        item = cell(row, index.get("item"))
        location = cell(row, index.get("location"))
        item_text = "" if is_blank(item) else str(item).strip()
        reasons = []
        if item_text.lower() in TOTAL_ITEMS:
            reasons.append("totals row")
        if is_blank(item):
            reasons.append("item")
        if is_blank(location):
            reasons.append("location")
        if date_status == "ambiguous":
            reasons.append(date_detail)
        elif date_status != "ok":
            reasons.append("date")
        if in_status == "bad" or out_status == "bad":
            reasons.append("quantity")
        elif in_status == "blank" and out_status == "blank":
            reasons.append("quantity in and quantity out")
        lines.append(
            {
                "file": file_name,
                "sheet": sheet_name,
                "row": row_number,
                "item": item_text,
                "location": "" if is_blank(location) else str(location).strip(),
                "date": moved_on,
                "movement_type": cell(row, index.get("movement_type")),
                "quantity_in": Decimal(0) if in_status == "blank" else quantity_in,
                "quantity_out": Decimal(0) if out_status == "blank" else quantity_out,
                "run": not reasons,
                "reasons": reasons,
            }
        )
    return lines


def key_of(line: dict) -> tuple[str, str]:
    return (line["item"].lower(), line["location"].lower())


def analyse(loaded: dict) -> dict:
    stock = loaded["stock"]
    movements = loaded["movements"]
    stock_run = [line for line in stock if line["run"]]
    move_run = [line for line in movements if line["run"]]
    stock_keys = {key_of(line) for line in stock_run}
    move_keys = {key_of(line) for line in move_run}

    flags = []

    def add_flag(line: dict, test: str, detail: str) -> None:
        flags.append(
            {
                "file": line["file"],
                "sheet": line["sheet"],
                "row": line["row"],
                "test": test,
                "item": line["item"],
                "location": line["location"],
                "detail": detail,
            }
        )

    negative = []
    for line in stock_run:
        if line["quantity"] < 0:
            negative.append(line)
            add_flag(line, "Negative quantity", f"quantity {line['quantity']}")

    value_tested = []
    value_not_run = []
    value_flags = []
    for line in stock_run:
        both = line["cost_status"] == "ok" and line["value_status"] == "ok"
        if not both:
            value_not_run.append(line)
            continue
        value_tested.append(line)
        if not money_equal(line["quantity"], line["unit_cost"], line["value"]):
            value_flags.append(line)
            extended = (line["quantity"] * line["unit_cost"]).quantize(CENT, rounding=ROUND_HALF_UP)
            add_flag(
                line,
                "Value does not equal quantity times unit cost",
                f"value {line['value']} vs {extended}",
            )

    move_without_stock = []
    for line in move_run:
        if key_of(line) not in stock_keys:
            move_without_stock.append(line)
            add_flag(line, "Movement with no stock row", f"{line['item']} / {line['location']}")

    stock_without_move = []
    for line in stock_run:
        if key_of(line) not in move_keys:
            stock_without_move.append(line)
            add_flag(line, "Stock row with no movement", f"{line['item']} / {line['location']}")

    negative_moves = []
    for line in move_run:
        if line["quantity_in"] < 0 or line["quantity_out"] < 0:
            negative_moves.append(line)
            add_flag(
                line,
                "Negative movement quantity",
                f"in {line['quantity_in']}, out {line['quantity_out']}",
            )

    duplicate_groups: dict[tuple, list[dict]] = defaultdict(list)
    for line in move_run:
        movement_type = "" if line["movement_type"] is None else str(line["movement_type"]).strip().lower()
        identity = (
            line["item"].lower(),
            line["location"].lower(),
            line["date"],
            movement_type,
            line["quantity_in"],
            line["quantity_out"],
        )
        duplicate_groups[identity].append(line)
    duplicate_moves = []
    for group in duplicate_groups.values():
        if len(group) < 2:
            continue
        for line in group:
            duplicate_moves.append(line)
            add_flag(line, "Duplicate movement", f"{len(group)} copies of the same movement")

    wash_flags = []
    wash_groups: dict[tuple, list[dict]] = defaultdict(list)
    for line in move_run:
        wash_groups[(line["item"].lower(), line["location"].lower(), line["date"])].append(line)
    for group in wash_groups.values():
        quantities_in = {line["quantity_in"] for line in group if line["quantity_in"] > 0}
        quantities_out = {line["quantity_out"] for line in group if line["quantity_out"] > 0}
        matched = quantities_in & quantities_out
        if not matched:
            continue
        for line in group:
            sides = []
            if line["quantity_in"] in matched:
                sides.append(f"in {line['quantity_in']}")
            if line["quantity_out"] in matched:
                sides.append(f"out {line['quantity_out']}")
            if not sides:
                continue
            wash_flags.append(line)
            add_flag(line, "Wash", ", ".join(sides))

    both_sides = []
    for line in move_run:
        if line["quantity_in"] > 0 and line["quantity_out"] > 0:
            both_sides.append(line)
            add_flag(
                line,
                "Both sides on one line",
                f"in {line['quantity_in']}, out {line['quantity_out']}",
            )

    latest_as_of: dict[tuple[str, str], date] = {}
    for line in stock_run:
        current = latest_as_of.get(key_of(line))
        if current is None or line["as_of"] > current:
            latest_as_of[key_of(line)] = line["as_of"]
    after_as_of = []
    after_not_run = []
    for line in move_run:
        as_of = latest_as_of.get(key_of(line))
        if as_of is None:
            after_not_run.append(line)
            continue
        if line["date"] > as_of:
            after_as_of.append(line)
            add_flag(line, "Movement after the as-of date", f"{line['date'].isoformat()} is after {as_of.isoformat()}")

    month_end_rows = []
    last_day_flags = []
    by_month: dict[tuple[int, int], list[dict]] = defaultdict(list)
    for line in move_run:
        by_month[(line["date"].year, line["date"].month)].append(line)
    for (year, month), lines in sorted(by_month.items()):
        days = calendar.monthrange(year, month)[1]
        last = date(year, month, days)
        on_last = [line for line in lines if line["date"] == last]
        month_end_rows.append(
            {
                "month": f"{year:04d}-{month:02d}",
                "lines": len(lines),
                "last_day": last,
                "on_last": len(on_last),
                "last_share": f"{len(on_last)}/{len(lines)}",
                "ordinary_share": f"1/{days}",
                "flagged": "No",
            }
        )
        if len(lines) < 8:
            continue
        if len(on_last) / len(lines) >= 2 / days:
            month_end_rows[-1]["flagged"] = "Yes"
            for line in on_last:
                last_day_flags.append(line)
                add_flag(
                    line,
                    "Last day of the month",
                    f"{last.isoformat()} holds {len(on_last)}/{len(lines)} lines against an ordinary daily share of 1/{days}",
                )
    last_day_not_run = [line for line in move_run if len(by_month[(line["date"].year, line["date"].month)]) < 8]

    cost_tested = []
    cost_not_run = []
    cost_flags = []
    for line in stock_run:
        if line["quantity"] == 0:
            cost_not_run.append(line)
            continue
        if line["cost_status"] == "bad":
            cost_not_run.append(line)
            continue
        cost_tested.append(line)
        unusable = line["cost_status"] == "blank" or line["unit_cost"] <= 0
        if unusable:
            cost_flags.append(line)
            shown = "blank" if line["cost_status"] == "blank" else str(line["unit_cost"])
            add_flag(line, "Zero or unusable cost", f"unit cost {shown}")

    costs_by_item: dict[str, set[Decimal]] = defaultdict(set)
    cost_lines_by_item: dict[str, list[dict]] = defaultdict(list)
    for line in stock_run:
        if line["cost_status"] != "ok":
            continue
        costs_by_item[line["item"].lower()].add(line["unit_cost"])
        cost_lines_by_item[line["item"].lower()].append(line)
    multi_flags = []
    multi_tested = []
    for item_key, lines in cost_lines_by_item.items():
        multi_tested.extend(lines)
        distinct = costs_by_item[item_key]
        if len(distinct) > 1:
            shown = ", ".join(str(cost) for cost in sorted(distinct))
            for line in lines:
                multi_flags.append(line)
                add_flag(line, "More than one unit cost", f"unit costs {shown}")

    bridge = []
    on_hand: dict[tuple, Decimal] = defaultdict(lambda: Decimal(0))
    labels: dict[tuple, tuple[str, str, date]] = {}
    dates_for: dict[tuple[str, str], set] = defaultdict(set)
    for line in stock_run:
        item_key = (*key_of(line), line["as_of"])
        on_hand[item_key] += line["quantity"]
        labels[item_key] = (line["item"], line["location"], line["as_of"])
        dates_for[key_of(line)].add(line["as_of"])
    net: dict[tuple[str, str], Decimal] = defaultdict(lambda: Decimal(0))
    for line in move_run:
        net[key_of(line)] += line["quantity_in"] - line["quantity_out"]
    for item_key in sorted(on_hand, key=lambda key: (key[0], key[1], key[2] or date.min)):
        item, location, as_of = labels[item_key]
        pair = (item_key[0], item_key[1])
        movement_net = net.get(pair, Decimal(0)) if len(dates_for[pair]) == 1 else Decimal(0)
        difference = on_hand[item_key] - movement_net
        bridge.append(
            {
                "item": item,
                "location": location,
                "quantity_on_hand": on_hand[item_key],
                "movement_net": movement_net,
                "difference": difference,
                "label": "unreconciled",
                "as_of": as_of,
            }
        )

    not_run = []
    for line in stock:
        if line["run"]:
            continue
        not_run.append(
            {
                "file": line["file"],
                "sheet": line["sheet"],
                "row": line["row"],
                "population": "stock",
                "item": line["item"],
                "location": line["location"],
                "missing": ", ".join(line["reasons"]),
            }
        )
    for line in movements:
        if line["run"]:
            continue
        not_run.append(
            {
                "file": line["file"],
                "sheet": line["sheet"],
                "row": line["row"],
                "population": "movements",
                "item": line["item"],
                "location": line["location"],
                "missing": ", ".join(line["reasons"]),
            }
        )

    def rate(flagged: int, tested: int) -> str:
        if tested == 0:
            return ""
        return f"{flagged}/{tested}"

    tests = [
        ("Negative quantity", len(stock_run), 0, len(negative)),
        (
            "Value equals quantity times unit cost",
            len(value_tested),
            len(value_not_run),
            len(value_flags),
        ),
        ("Movement with no stock row", len(move_run), 0, len(move_without_stock)),
        ("Stock row with no movement", len(stock_run), 0, len(stock_without_move)),
        ("Zero or unusable cost", len(cost_tested), len(cost_not_run), len(cost_flags)),
        ("More than one unit cost", len(multi_tested), len(stock_run) - len(multi_tested), len(multi_flags)),
        ("Negative movement quantity", len(move_run), 0, len(negative_moves)),
        ("Duplicate movement", len(move_run), 0, len(duplicate_moves)),
        ("Wash", len(move_run), 0, len(wash_flags)),
        ("Both sides on one line", len(move_run), 0, len(both_sides)),
        ("Movement after the as-of date", len(move_run) - len(after_not_run), len(after_not_run), len(after_as_of)),
        ("Last day of the month", len(move_run) - len(last_day_not_run), len(last_day_not_run), len(last_day_flags)),
    ]
    population_rows = [
        ("Stock lines", len(stock), len(stock) - len(stock_run), len(stock_run), "", "", "Received lines on classified stock sheets."),
        (
            "Movement lines",
            len(movements),
            len(movements) - len(move_run),
            len(move_run),
            "",
            "",
            "Received lines on classified movement sheets.",
        ),
    ]
    for name, tested, skipped, flagged in tests:
        note = VALUE_RULE if name == "Value equals quantity times unit cost" else ""
        population_rows.append((name, "", skipped, tested, flagged, rate(flagged, tested), note))

    return {
        "files": loaded["files"],
        "populations": population_rows,
        "flags": flags,
        "bridge": bridge,
        "month_end": month_end_rows,
        "not_run": not_run,
        "profiles": loaded["profiles"],
    }


HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
TITLE_FONT = Font(bold=True, name="Calibri", size=16, color="1F3A5F")
LABEL_FONT = Font(bold=True, name="Calibri", size=11)
BODY_FONT = Font(name="Calibri", size=11)
THIN = Border(
    left=Side(style="thin", color="D9D4CB"),
    right=Side(style="thin", color="D9D4CB"),
    top=Side(style="thin", color="D9D4CB"),
    bottom=Side(style="thin", color="D9D4CB"),
)
FLAG_STATEMENT = "A flag is a review item. It is not a finding."


def workpaper_name(when: datetime | None = None) -> str:
    stamp = (when or datetime.now()).strftime("%Y%m%d-%H%M%S")
    return f"inventory-audit-{stamp}.xlsx"


def write_cover(workbook: Workbook, result: dict, prepared: datetime) -> None:
    cover = workbook.active
    cover.title = "Cover"
    as_of_dates = sorted({row["as_of"] for row in result["bridge"] if row["as_of"]})
    if not as_of_dates:
        period = "No as-of date on the bridge"
    elif len(as_of_dates) == 1:
        period = as_of_dates[0].isoformat()
    else:
        period = f"{as_of_dates[0].isoformat()} to {as_of_dates[-1].isoformat()}"
    sources = ", ".join(row["file"] for row in result["files"]) or "None"
    rows = [
        ("Inventory audit working paper", ""),
        (FLAG_STATEMENT, ""),
        ("Purpose", "Run the written stock and movement tests on the mapped sheets."),
        ("Prepared", prepared.strftime("%Y-%m-%d %H:%M")),
        ("Period covered by the bridge", period),
        ("Source files", sources),
        ("Preparer", ""),
        ("Reviewer", ""),
        ("Sheets", "Cover, Populations, Flags, Bridge, Month-end, Not run, Other sheets"),
    ]
    for label, value in rows:
        cover.append([label, value])
    cover.append([])
    cover.append(["Tests not run", "Reason"])
    for name, reason in OUTSIDE_SCOPE:
        cover.append([name, reason])
    cover["A1"].font = TITLE_FONT
    cover["A2"].font = Font(italic=True, name="Calibri", size=11)
    cover.merge_cells("A1:B1")
    cover.merge_cells("A2:B2")
    for row_number in range(3, 10):
        cover.cell(row_number, 1).font = LABEL_FONT
        cover.cell(row_number, 2).font = BODY_FONT
        cover.cell(row_number, 2).alignment = Alignment(wrap_text=True, vertical="center")
    style_header_row(cover, 11)
    for row_number in range(12, 12 + len(OUTSIDE_SCOPE)):
        for column in (1, 2):
            cover.cell(row_number, column).font = BODY_FONT
            cover.cell(row_number, column).border = THIN
            cover.cell(row_number, column).alignment = Alignment(wrap_text=True, vertical="center")
    cover.append([])
    review_header = cover.max_row + 1
    cover.append(["Review of the flags", "Fill Disposition on the Flags sheet. These counts update in Excel."])
    cover.append(["Raised", '=COUNTA(Flags!D2:D5000)'])
    cover.append(["Not yet reviewed", '=COUNTIFS(Flags!D2:D5000,"<>",Flags!H2:H5000,"")'])
    cover.append(["Confirmed for review", '=COUNTIF(Flags!H2:H5000,"Confirmed for review")'])
    cover.append(["False alarm", '=COUNTIF(Flags!H2:H5000,"False alarm")'])
    cover.append(["Needs more evidence", '=COUNTIF(Flags!H2:H5000,"Needs more evidence")'])
    cover.append(["Conclusion", ""])
    style_header_row(cover, review_header)
    for row_number in range(review_header + 1, cover.max_row + 1):
        cover.cell(row_number, 1).font = LABEL_FONT
        cover.cell(row_number, 2).font = BODY_FONT
        cover.cell(row_number, 2).alignment = Alignment(wrap_text=True, vertical="center")
    cover.row_dimensions[cover.max_row].height = 48
    cover.column_dimensions["A"].width = 36
    cover.column_dimensions["B"].width = 88
    cover.row_dimensions[1].height = 24
    cover.row_dimensions[6].height = 32
    cover.page_setup.orientation = "portrait"
    cover.page_setup.fitToHeight = 1
    cover.freeze_panes = None
    cover.sheet_view.showGridLines = False
    cover.sheet_properties.tabColor = "1F3A5F"


def style_header_row(sheet, row_number: int) -> None:
    for cell in sheet[row_number]:
        if cell.value is None:
            continue
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.border = THIN


def style_data_sheet(
    sheet,
    header_row: int = 1,
    number_columns: tuple[int, ...] = (),
    date_columns: tuple[int, ...] = (),
    use_filter: bool = True,
) -> None:
    style_header_row(sheet, header_row)
    last_column = sheet.max_column
    for row in sheet.iter_rows(min_row=header_row + 1, max_row=sheet.max_row, max_col=last_column):
        if all(cell.value is None for cell in row):
            continue
        for cell in row:
            cell.font = BODY_FONT
            cell.border = THIN
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if cell.column in number_columns and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"
            if cell.column in date_columns and cell.value:
                cell.number_format = "YYYY-MM-DD"
    sheet.freeze_panes = f"A{header_row + 1}"
    if use_filter:
        sheet.auto_filter.ref = f"A{header_row}:{get_column_letter(last_column)}{max(sheet.max_row, header_row)}"
    sheet.print_title_rows = f"{header_row}:{header_row}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_margins = PageMargins(left=0.5, right=0.5, top=0.75, bottom=0.75, header=0.3, footer=0.3)
    sheet.oddHeader.left.text = "Inventory audit"
    sheet.oddHeader.right.text = FLAG_STATEMENT
    sheet.oddFooter.left.text = "Working paper"
    sheet.oddFooter.right.text = "Page &P of &N"
    for column in sheet.columns:
        letter = column[0].column_letter
        width = max((len(str(cell.value)) if cell.value is not None else 0) for cell in column)
        sheet.column_dimensions[letter].width = min(max(width + 2, 12), 42)


def write_workbook(result: dict, destination: Path, prepared: datetime | None = None) -> None:
    prepared = prepared or datetime.now()
    workbook = Workbook()
    write_cover(workbook, result, prepared)

    populations = workbook.create_sheet("Populations")
    populations.append(["File", "Status", "Detail"])
    for file_row in result["files"]:
        populations.append([file_row["file"], file_row["status"], file_row["detail"]])
    populations.append([])
    population_header = populations.max_row + 1
    populations.append(["Population", "Received", "Not run", "Tested", "Flagged", "Flag rate", "Note"])
    for row in result["populations"]:
        populations.append(list(row))
    populations.append([])
    outside_header = populations.max_row + 1
    populations.append(["Outside this run", "Status", "Reason"])
    for name, reason in OUTSIDE_SCOPE:
        populations.append([name, "Not run", reason])

    flags = workbook.create_sheet("Flags")
    flags.append(["File", "Sheet", "Row", "Test", "Item", "Location", "Detail", "Disposition", "Review note"])
    for row in result["flags"]:
        flags.append([row["file"], row["sheet"], row["row"], row["test"], row["item"], row["location"], row["detail"], "", ""])
    if flags.max_row == 1:
        flags.append(["No flags", "", "", "", "", "", "", "", ""])
    else:
        disposition = DataValidation(
            type="list",
            formula1='"Confirmed for review,False alarm,Needs more evidence"',
            allow_blank=True,
        )
        disposition.error = "Choose a disposition from the list."
        disposition.errorTitle = "Disposition"
        disposition.add("H2:H5000")
        flags.add_data_validation(disposition)

    bridge = workbook.create_sheet("Bridge")
    bridge.append(["Item", "Location", "Quantity on hand", "Movement net", "Difference", "Label", "As of"])
    for row in result["bridge"]:
        bridge.append(
            [
                row["item"],
                row["location"],
                excel_number(row["quantity_on_hand"]),
                excel_number(row["movement_net"]),
                excel_number(row["difference"]),
                row["label"],
                row["as_of"],
            ]
        )

    month_end = workbook.create_sheet("Month-end")
    month_end.append(
        ["Month", "Movement lines", "Last day", "Lines on last day", "Last-day share", "Ordinary daily share", "Flagged"]
    )
    for row in result["month_end"]:
        month_end.append(
            [
                row["month"],
                row["lines"],
                row["last_day"],
                row["on_last"],
                row["last_share"],
                row["ordinary_share"],
                row["flagged"],
            ]
        )

    not_run = workbook.create_sheet("Not run")
    not_run.append(["File", "Sheet", "Row", "Population", "Item", "Location", "Missing field"])
    for row in result["not_run"]:
        not_run.append(
            [row["file"], row["sheet"], row["row"], row["population"], row["item"], row["location"], row["missing"]]
        )

    other = workbook.create_sheet("Other sheets")
    other.append(["File", "Sheet", "Note", "Columns", "Data rows", "Duplicate rows", "Blank rates", "Guessed types"])
    for row in result["profiles"]:
        other.append(
            [
                row["file"],
                row["sheet"],
                row["note"],
                row["columns"],
                row["data_rows"],
                row["duplicate_rows"],
                row["blank_rates"],
                row["guessed_types"],
            ]
        )

    style_data_sheet(populations, 1, use_filter=False)
    style_header_row(populations, population_header)
    style_header_row(populations, outside_header)
    style_data_sheet(flags, 1)
    style_data_sheet(bridge, 1, number_columns=(3, 4, 5), date_columns=(7,))
    style_data_sheet(month_end, 1, date_columns=(3,))
    style_data_sheet(not_run, 1)
    style_data_sheet(other, 1)
    cover = workbook["Cover"]
    cover.page_setup.paperSize = cover.PAPERSIZE_A4
    cover.page_setup.fitToWidth = 1
    cover.sheet_properties.pageSetUpPr.fitToPage = True
    cover.page_margins = PageMargins(left=0.6, right=0.6, top=0.7, bottom=0.7, header=0.3, footer=0.3)
    cover.oddFooter.left.text = FLAG_STATEMENT
    cover.oddFooter.right.text = "Page &P of &N"
    cover.oddHeader.right.text = prepared.strftime("%Y-%m-%d %H:%M")
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)


def excel_number(value: Decimal):
    integral = value.to_integral_value()
    if value == integral:
        return int(integral)
    return float(value)


def default_output(folder: Path) -> Path:
    stamp = date.today().isoformat()
    return folder.parent / f"{folder.name}-{stamp}.xlsx"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Review inventory workbooks in a folder.")
    parser.add_argument("folder", type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args(argv)
    folder = args.folder
    if not folder.is_dir():
        print(f"Folder not found: {folder}", file=sys.stderr)
        return 1
    result = analyse(load_folder(folder))
    destination = args.output or default_output(folder)
    write_workbook(result, destination)
    stock = result["populations"][0]
    movements = result["populations"][1]
    print(f"Wrote {destination}")
    print(f"Stock received {stock[1]}, not run {stock[2]}, tested {stock[3]}")
    print(f"Movements received {movements[1]}, not run {movements[2]}, tested {movements[3]}")
    print(f"Flags {len(result['flags'])}")
    print(f"Bridge pairs {len(result['bridge'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

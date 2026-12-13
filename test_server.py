"""Tests for the column-map page. The server must already be on 127.0.0.1:8765."""

from __future__ import annotations

import json
import uuid
from datetime import date
from pathlib import Path
from urllib.request import Request, urlopen

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent
BASE = "http://127.0.0.1:8765"
AS_OF = date(2026, 3, 31)


def multipart(files: list[tuple[str, bytes]], mapping: dict | None = None) -> tuple[bytes, str]:
    boundary = "----inventory" + uuid.uuid4().hex
    chunks: list[bytes] = []
    for name, payload in files:
        chunks.append(
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="files"; filename="{name}"\r\n'
            "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode()
        )
        chunks.append(payload)
        chunks.append(b"\r\n")
    if mapping is not None:
        body = json.dumps(mapping).encode()
        chunks.append(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"map\"\r\n"
            "Content-Type: application/json\r\n\r\n".encode()
        )
        chunks.append(body)
        chunks.append(b"\r\n")
    chunks.append(f"--{boundary}--\r\n".encode())
    return b"".join(chunks), boundary


def post(path: str, files: list[tuple[str, bytes]], mapping: dict | None = None) -> tuple[int, dict]:
    payload, boundary = multipart(files, mapping)
    request = Request(
        BASE + path,
        data=payload,
        method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
    )
    with urlopen(request) as response:
        return response.status, json.loads(response.read().decode())


def workbook_bytes(sheets: list[tuple[str, list, list]]) -> bytes:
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
    from io import BytesIO

    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def population(summary: dict, name: str) -> dict:
    return next(row for row in summary["populations"] if row["name"] == name)


def main() -> None:
    problems = []

    def expect(condition: bool, message: str) -> None:
        print(("ok " if condition else "FAIL ") + message)
        if not condition:
            problems.append(message)

    with urlopen(BASE + "/") as page:
        html = page.read().decode()
        expect(page.status == 200 and "Inventory column map" in html, "page opens")

    odd = (ROOT / "fixtures" / "mapped.xlsx").read_bytes()
    status, preview = post("/api/preview", [("mapped.xlsx", odd)])
    sheet = preview["files"][0]["sheets"][0]
    expect(status == 200 and sheet["suggested_kind"] == "ignore", "odd headers are not guessed as stock")
    expect(sheet["rows"][0][0] == "Item No", "preview shows the real header")

    mapped = {
        "mapped.xlsx": {
            "Odd names": {
                "kind": "stock",
                "header_row": 1,
                "columns": {"item": 0, "location": 1, "quantity": 2, "as_of": 3, "unit_cost": 4, "value": 5},
            }
        }
    }
    status, run = post("/api/run", [("mapped.xlsx", odd)], mapped)
    stock = population(run["summary"], "Stock lines")
    flags = {(row["item"], row["test"]) for row in run["summary"]["flags"]}
    expect(status == 200 and stock["tested"] == 2, f"mapped odd sheet tested 2 lines, got {stock}")
    expect(("SKU-1", "Negative quantity") in flags, "mapped sheet flags the negative quantity")
    expect(run["workbook_base64"].startswith("UEs"), "workpaper is an xlsx download")

    titled = workbook_bytes(
        [
            (
                "Banner",
                None,
                [
                    ["Inventory listing", None, None, None, None, None],
                    ["Material", "Warehouse", "Qty", "Stock date", "Cost", "Amount"],
                    ["BOLT", "WH-A", 4, AS_OF, 2, 8],
                ],
            )
        ]
    )
    status, preview = post("/api/preview", [("titled.xlsx", titled)])
    banner = preview["files"][0]["sheets"][0]
    expect(banner["suggested_header_row"] == 2 and banner["suggested_kind"] == "stock", "title row is not the suggested header")
    status, run = post(
        "/api/run",
        [("titled.xlsx", titled)],
        {
            "titled.xlsx": {
                "Banner": {
                    "kind": "stock",
                    "header_row": 2,
                    "columns": {"item": 0, "location": 1, "quantity": 2, "as_of": 3, "unit_cost": 4, "value": 5},
                }
            }
        },
    )
    expect(population(run["summary"], "Stock lines")["tested"] == 1, "header row 2 is the stock table")
    expect(run["summary"]["flag_count"] == 1, "the titled stock line has no movement, one flag")

    status, run = post(
        "/api/run",
        [("titled.xlsx", titled)],
        {"titled.xlsx": {"Banner": {"kind": "stock", "header_row": 2, "columns": {"item": 0}}}},
    )
    notes = [row["note"] for row in run["summary"]["other_sheets"]]
    expect(any("missing" in note.lower() for note in notes), f"a partial map is left out, notes {notes}")
    expect(population(run["summary"], "Stock lines")["received"] == 0, "a partial map adds no stock lines")

    status, run = post(
        "/api/run",
        [("titled.xlsx", titled)],
        {
            "titled.xlsx": {
                "Banner": {
                    "kind": "stock",
                    "header_row": 2,
                    "columns": {"item": 0, "location": 0, "quantity": 2, "as_of": 3},
                }
            }
        },
    )
    notes = [row["note"] for row in run["summary"]["other_sheets"]]
    expect(any("same column" in note.lower() for note in notes), f"one column cannot fill two fields, notes {notes}")

    clean = (ROOT / "fixtures" / "clean" / "stock.xlsx").read_bytes()
    moves = (ROOT / "fixtures" / "clean" / "movements.xlsx").read_bytes()
    status, preview = post("/api/preview", [("stock.xlsx", clean), ("movements.xlsx", moves)])
    kinds = {sheet["name"]: sheet["suggested_kind"] for file in preview["files"] for sheet in file["sheets"]}
    expect(kinds.get("Stock on hand") == "stock" and kinds.get("Movements") == "movements", f"clean files are suggested, got {kinds}")
    mapping = {}
    for file in preview["files"]:
        mapping[file["name"]] = {
            sheet["name"]: {
                "kind": sheet["suggested_kind"],
                "header_row": sheet["suggested_header_row"],
                "columns": sheet["suggested_columns"],
            }
            for sheet in file["sheets"]
        }
    status, run = post("/api/run", [("stock.xlsx", clean), ("movements.xlsx", moves)], mapping)
    expect(population(run["summary"], "Stock lines")["tested"] == 5, "clean stock stays 5")
    expect(population(run["summary"], "Movement lines")["tested"] == 8, "clean movements stay 8")
    expect(run["summary"]["flag_count"] == 0, "clean map run has no flags")

    try:
        post("/api/run", [])
        expect(False, "an empty upload is rejected")
    except Exception as exc:
        expect("400" in str(exc) or "workbook" in str(exc).lower(), f"an empty upload is rejected ({exc})")

    if problems:
        print(f"FAILED {len(problems)}")
        raise SystemExit(1)
    print("PASSED")


if __name__ == "__main__":
    main()

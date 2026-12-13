"""Check the four forensic tests on a folder built to trip them."""

from datetime import date
from pathlib import Path

from openpyxl import Workbook

from inventory_audit import analyse, load_folder, write_workbook

ROOT = Path(__file__).resolve().parent
FOLDER = ROOT / "fixtures" / "forensic"
AS_OF = date(2026, 3, 31)


def build() -> None:
    FOLDER.mkdir(parents=True, exist_ok=True)
    stock = Workbook()
    sheet = stock.active
    sheet.title = "Stock"
    sheet.append(["item", "location", "quantity on hand", "as-of date", "unit cost", "value"])
    for item in ("WASH-1", "BOTH-1", "LATE-1", "END-1", "SMALL-1"):
        sheet.append([item, "WH-A", 1, AS_OF, 1, 1])
    stock.save(FOLDER / "stock.xlsx")

    moves = Workbook()
    sheet = moves.active
    sheet.title = "Moves"
    sheet.append(["item", "location", "date", "movement type", "quantity in", "quantity out"])
    sheet.append(["WASH-1", "WH-A", date(2026, 3, 10), "receipt", 10, 0])
    sheet.append(["WASH-1", "WH-A", date(2026, 3, 10), "issue", 0, 10])
    sheet.append(["BOTH-1", "WH-A", date(2026, 3, 11), "transfer", 4, 2])
    sheet.append(["LATE-1", "WH-A", date(2026, 4, 2), "receipt", 1, 0])
    for _ in range(8):
        sheet.append(["END-1", "WH-A", date(2026, 5, 31), "receipt", 1, 0])
    for day in (1, 2, 30):
        sheet.append(["SMALL-1", "WH-A", date(2026, 4, day), "receipt", 1, 0])
    moves.save(FOLDER / "moves.xlsx")


def main() -> None:
    build()
    result = analyse(load_folder(FOLDER))
    write_workbook(result, ROOT / "fixtures" / "forensic-workpaper.xlsx")
    flags = [(row["item"], row["test"]) for row in result["flags"]]
    problems = []

    def expect(condition: bool, message: str) -> None:
        print(("ok " if condition else "FAIL ") + message)
        if not condition:
            problems.append(message)

    expect(flags.count(("WASH-1", "Wash")) == 2, "wash flags both lines")
    expect(("WASH-1", "Both sides on one line") not in flags, "a wash across two lines is not both sides")
    expect(("BOTH-1", "Both sides on one line") in flags, "both sides flags 4 in and 2 out")
    expect(("BOTH-1", "Wash") not in flags, "4 in and 2 out is not a wash")
    expect(("LATE-1", "Movement after the as-of date") in flags, "2 April is after 31 March")
    expect(flags.count(("END-1", "Last day of the month")) == 8, "eight lines on 31 May are flagged")
    expect(("SMALL-1", "Last day of the month") not in flags, "three April lines are below the minimum")
    month = {row["month"]: row for row in result["month_end"]}
    expect(month["2026-04"]["flagged"] == "No" and month["2026-04"]["last_share"] == "1/4", "April rate is shown and not flagged")
    expect(month["2026-05"]["flagged"] == "Yes" and month["2026-05"]["ordinary_share"] == "1/31", "May last day is flagged against 1/31")
    if problems:
        raise SystemExit(1)
    print("FORENSIC PASSED")


if __name__ == "__main__":
    main()

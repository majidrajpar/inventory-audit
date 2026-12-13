# Inventory audit

Local review of Excel stock-on-hand and inventory-movement workbooks. You point at a folder, or you upload the files and map the columns. The script runs a fixed list of tests and writes one workpaper.

A flag is a review item. It is not a finding. A zero flag count means these tests did not trip. It is not a conclusion that inventory is fairly stated.

## What it tests

Stock needs item, location, quantity on hand, and an as-of date. Unit cost and extended value are optional.

Movements need item, location, date, movement type, quantity in, and quantity out.

Rows match on item and location after trim and lower case. A sheet that matches both lists is left out.

The workpaper records lines received, lines not run, lines tested, and flags. Lines missing a required field are not run. They are not treated as clean, and they are not flags.

Tests:

1. Negative quantity on hand.
2. Extended value equals quantity times unit cost, rounded to the cent, half up, when both cost and value are present.
3. Movement whose item and location have no tested stock row.
4. Stock row whose item and location have no tested movement.
5. Unit cost blank, zero, or negative when quantity is not zero.
6. Same item with more than one unit cost across locations. No tolerance. 2.5 and 2.50 are one cost.
7. Negative movement quantity.
8. Duplicate movement on item, location, date, type, quantity in, and quantity out. Both copies are flagged.
9. Wash: the same item, location, and date has a quantity in that equals a quantity out.
10. Quantity in and quantity out both above zero on one line.
11. Movement date later than the latest stock as-of for that item and location.
12. Last day of the month, only when that month has at least eight tested movements and the last-day share is at least twice the ordinary daily share.

The bridge is quantity on hand minus (quantity in minus quantity out), by item, location, and as-of date. It is labelled unreconciled even when the difference is zero. It is not a flag. When one item and location has more than one as-of date, the movement net is not allocated across those dates.

These are named as not run, because the source is not in the folder: physical count attendance, ledger tie-out, net realizable value, and shipping or receiving cutoff.

## Run a folder

```powershell
pip install -e .
python -m inventory_audit fixtures\clean
```

`pip` also installs an `inventory-audit` command. On this machine that command lands in the user Scripts folder, which may not be on `PATH`. `python -m inventory_audit` does not need that folder.

The workpaper is written next to the folder as `{folder name}-{YYYY-MM-DD}.xlsx`. `--output` sets another path. The script reads `.xlsx` and `.xlsm` in that folder only. It skips `~$` lock files and does not open subfolders. A file that will not open is listed and left out of the populations.

Without a column map, sheets are classified from header aliases. A title row above the header is skipped. A mapped column is trusted: the script does not swap a column because the values look like another field.

## Upload and map

```powershell
python server.py
```

Open http://127.0.0.1:8765/ . The page listens on this machine only. Upload one or more workbooks, choose **Read columns**, set each sheet to stock, movements, or left out, pick the header row, and map the fields. **Run audit** downloads `inventory-audit-YYYYMMDD-HHMMSS.xlsx`.

The workpaper has Cover, Populations, Flags, Bridge, Month-end, Not run, and Other sheets. Flags has blank Disposition and Review note columns. The cover counts those dispositions in Excel. The script does not turn a flag into a finding. Conclusion is left blank.

## Checks

From this folder:

```powershell
python stress_test.py
python forensic_test.py
python hypothesis_run.py
python server.py
python test_server.py
```

`test_server.py` expects the page to be running on port 8765.

## Limits

Cover formulas count flag rows 2 through 5000. Excel stores numbers as IEEE values, so integers past 2^53 follow the value stored in the workbook. `1.250` and `(1,250)` are not run. Duplicate movements are flagged and still change the bridge. Two as-of dates for one item and location do not share the movement net.

## License

MIT. See [LICENSE](LICENSE).

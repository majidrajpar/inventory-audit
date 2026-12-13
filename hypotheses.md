# Hypotheses that try to break the inventory audit

Written before the next run. A hypothesis fails when the workpaper does that thing. A flag stays a review item. These are attacks, not findings.

1. **Title row.** The first cell is "Inventory listing" and the real header is the next row, with a negative quantity under it. Broken if that negative quantity is not a flag.
2. **Two header rows.** Row 1 is the field names and row 2 is the units ("code", "site", "pcs"). Broken if row 2 is tested as a stock line, or if the lines under it are not tested.
3. **Header "as of date".** The as-of column is named `as of date`, which is not on the alias list. Broken if the sheet is classified as stock.
4. **Header "on-hand".** The quantity column is `on-hand`. Broken if the sheet is classified as stock.
5. **Header "item no".** The item column is `item no`. Broken if the sheet is classified as stock.
6. **Zero-width character in the header.** The item header is `item` plus a zero-width space. Broken if the sheet is classified as stock.
7. **Rich-text header.** The header cell is rich text whose visible word is `item`. Broken if the sheet is not classified as stock.
8. **First of two quantity columns.** The sheet has `quantity` (values `EA`) and, to its right, `quantity on hand` (the units). Broken if the script reads `EA` and drops the real quantity.
9. **First of two date columns.** A movement sheet has `date` (text notes) and, to its right, `posting date`. Broken if every line is not run because the note failed the date parse.
10. **Merged header.** `item` is merged across two columns. Broken if the item under the second column is blank and the line is not run.
11. **Banner in a merged cell.** A merged title sits above a normal header. Broken if the negative quantity under the real header is not a flag.
12. **Leading empty columns.** The table starts at column C. Broken if the sheet is not classified, or if the item and quantity are shifted.
13. **Repeated header mid-sheet.** The header is printed again after 20 lines. Broken if that repeated header is counted as tested, or if the lines below it are dropped.
14. **Totals row.** The last row is `Total` with a sum of the quantities. Broken if `Total` is absent from the flags and from Not run. It is not an item, and it is not a clean tested line.
15. **Formula with no cached value.** Quantity and value are formulas, and the file has no cached result. Broken if those cells are treated as real zeros or as clean tested lines.
16. **Excel date serial.** The as-of cell is the number `46112`, not a date type. Broken if the line is tested.
17. **Text date "31 March 2026".** Broken if the line is tested.
18. **Text date "03/04/2026".** Broken if the script does not record which calendar it chose. Day-first and month-first are both on the parse list, and this string fits both.
19. **Two-digit year "31/03/26".** Broken if the line is tested.
20. **Invalid date "31/04/2026".** Broken if the line is tested.
21. **Unicode minus.** Quantity is `−5` using U+2212, not a hyphen. Broken if this is not a negative-quantity flag.
22. **European thousands.** Quantity is `1.250` meaning one thousand two hundred fifty. Broken if the tested quantity is `1.25`.
23. **European decimal.** Unit cost is `2,50`. Broken if the cost is read as `250`, or if the value test uses that figure without the line being not run.
24. **Accounting parentheses on a positive thousands quantity.** Quantity is `(1,250)`. Broken if the line is flagged as negative.
25. **Currency suffix.** Unit cost is `2.50 USD`. Broken if the cost test treats it as blank, zero, or a parsed 2.50 without being not run.
26. **Float twin costs.** The same item is costed at two cells that both display `2.50` but are binary floats (`0.1 + 2.4` and `2.5`). Broken if the more-than-one-cost test flags the item.
27. **Half-cent extension.** Quantity `1`, unit cost `1.005`, value `1.01`. Broken if the value test flags the line or lets it pass without the cent rule being the one written down.
28. **Item stored as a number.** One sheet has item `100` as a number. The other has item `100.0` as a number. Broken if they do not match, or if they match `100` stored as text only on one side.
29. **Leading zeros.** Stock item `00120` and movement item `120`. Broken if the movement is treated as having a stock row.
30. **Casefold fold.** Stock item `straße` and movement item `strasse`. Broken if Python casefold joins them into one item.
31. **Internal spaces.** Location `WH A` on the stock row and `WH  A` on the movement. Broken if they match.
32. **Two as-of dates in one folder.** One stock file is 31 March and another is 31 December, same item and location. Broken if the quantities are summed onto one bridge line.
33. **Two stock rows, one negative.** The same item and location has `+10` and `−4`. Broken if the bridge shows only `6` and the negative row has no flag of its own.
34. **Negative movement.** Quantity on hand is positive. Quantity in is `−50`. Broken if the bridge moves and no flag names the negative movement.
35. **Duplicate movement.** The same receipt is on the sheet twice. Broken if the bridge net doubles and no flag names the duplicate.
36. **Ambiguous sheet.** The sheet has every stock column and every movement column, and the quantity is negative. Broken if the negative line is neither a flag nor named on Other sheets as ambiguous.
37. **Hidden sheet.** A very hidden sheet holds a negative quantity. Broken if that line is missing from both the flags and the file's sheet count.
38. **Chart sheet.** The workbook has a stock sheet and a chart sheet. Broken if the run stops before the stock sheet is tested.
39. **Password-protected workbook.** Broken if the run stops instead of listing that file as not opened.
40. **Macro workbook.** An `.xlsm` file has a negative quantity. Broken if the file is absent from Populations.
41. **Subfolder.** A workbook in a child folder has a negative quantity. Broken if that line is a flag. The written rule reads only the folder that was named.
42. **Output left in the source folder.** The workpaper from the first run is saved inside the folder, and the script is run again. Broken if received counts change, or if the run does not finish.
43. **Flag rate.** One line is flagged out of eight tested. Broken if the rate is shown as `12%` or `13%` rather than the exact fraction.
44. **Large quantity on the bridge.** Quantity on hand is larger than `2^53`. Broken if the bridge number is not the same integer as the sheet.
45. **Totals of a profile.** A non-inventory sheet has two identical rows. Broken if the duplicate count is not `1`, or if the blank rate is rounded to a whole percent when the exact rate is not a whole percent.

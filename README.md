# Excel Bot
A local desktop assistant for dataset entry and mathematical operations. It connects directly to Microsoft Excel via Windows COM; it does not use an AI API, simulate human keystrokes, or require a cloud account.

## Setup (Windows)
1. Install Python 3.10+ from https://www.python.org/downloads/ (include Tcl/Tk and Add Python to PATH).
2. Extract this ZIP. Install desktop Microsoft Excel if not already installed.
3. Double-click `start_bot.bat`, or run `python -m pip install -r requirements.txt` and `python excel_bot.py` from the folder.
4. Use Open Excel or open your workbook yourself. Check active workbook before writing.

Calculator and dataset preview work without Excel. Live worksheet operations require Windows and desktop Excel (not Excel Online or Android).

## Example workflow
1. Click Load example or import sample_data.csv. You can paste TSV directly from a spreadsheet or type CSV in the dataset panel.
2. Set start cell to A1 and click Write to active Excel sheet. Confirm the target workbook and range. Numbers convert to numeric cells; leading-zero and long identifiers remain text. Dataset entries are literal by default, including strings that resemble formulas. Dates remain text unless converted manually. Untick numeric conversion to keep all entries as text.
3. Run `set D1 Total`, then `fill D2:D5 = B2*C2`.
4. Run `set C7 Grand Total`, then `formula D7 = SUM(D2:D5)`; expected result: 168500.
5. Save the workbook via Excel or Save workbook as (choose a new .xlsx filename). Macro-enabled workbooks should be saved manually in Excel as .xlsm.

## Commands
| Command | Result |
|---|---|
| `calc 25*12` | 300 (local result) |
| `calc average(10,20,30)` | 20 |
| `calc percent(45,60)` | 75 |
| `calc sqrt(144)` | 12 |
| `calc 2^8` | 256 |
| `set A1 Revenue` | Write a literal value |
| `formula C2 = A2*B2` | Write an Excel formula |
| `fill C2:C10 = A2*B2` | Fill down one column, adjusting relative references |
| `formula F2 = AVERAGE(C2:C10)` | Excel range calculations |
| `formula F3 = IF(C2>100,"High","Low")` | Excel logical functions |
| `go C10` | Select a cell |
| `clear A2:C10` | Clear the range after confirmation |

Local calculator functions: sum, average, mean, min, max, round, abs, sqrt, median, count, stdev (sample), percent. Supports pi, e, +, -, *, /, //, %, ^, parentheses. Excel formula commands use Excel's English function syntax. No external-data formulas are intentionally supported. Only run trusted formula commands.

## Limits and safety
- Maximum 250,000 dataset cells per write and 5 MB input. Preview shows up to 20 rows and 12 columns; full data is written.
- Every sheet-changing command and dataset write requires confirmation. Edits can replace existing cells; make a backup first. COM edits may not be undoable through Excel's Undo history.
- The app does not use an LLM or interpret arbitrary natural-language commands. It uses the syntax above. It enters data via Excel automation, not keyboard simulation.
- Automated tests cover local parsing and calculation. Windows COM and the GUI require verification on your own Windows machine; they have not been exercised in the build environment.

Run local tests: `python -m unittest -v test_excel_bot.py`.

## Automated Jumia workflow

The new `jumia_bot.py` runs a complete staged workflow in a separate visible Excel instance. The original generic GUI remains available.

### Run on Windows

Install desktop Excel 2021 or Microsoft 365 and Python 3.10+. Copy the supplied `jumia.csv` into this repository directory (the full dataset is deliberately not published in this public repository). Then run in Git Bash, PowerShell or CMD:

```bash
python -m pip install -r requirements.txt
python jumia_bot.py jumia.csv
```

Excel opens a new workbook. Within the five-second grace period, bring the Excel window to the foreground and leave it focused. The bot enters the header and records into A1:K15297 for the supplied file. It uses keyboard-driven clipboard paste in small batches (25 rows by default), not simulated character-by-character keystrokes. Rows containing quotes, line breaks, formula-like prefixes or surrounding whitespace are inserted as literal text via COM to prevent corruption. Every batch and the final complete raw range are verified against the CSV; a mismatch stops the workflow before analysis. The clipboard is overwritten during keyboard entry.

For more visible, slower entry or a reliable direct-Excel alternative:

```bash
python jumia_bot.py jumia.csv --batch-size 1 --delay 0.25 --focus-wait 10
python jumia_bot.py jumia.csv --entry rows --batch-size 50 --delay 0.05
```

The second command uses COM instead of keyboard paste. Choose an unused output path with `--output another_analysis.xlsx` if the default exists. The bot never overwrites an existing output file. If interrupted, discard the partial unsaved workbook and restart. The source CSV is never edited.

### Operations (only after all raw data is verified)

- Raw 11 columns remain unchanged, as text; derived numeric columns L:U use Excel formulas.
- Parse EGP prices, percentages, ratings and review/verified-rating counts. For price ranges use the lower endpoint, and flag them; estimated savings from different endpoints may not represent an actual SKU-level saving.
- Calculate price savings, calculated discount, and missing review indicators. Unknown review counts remain blank. Zero ratings are excluded from rated averages.
- Summary: listing and distinct ID counts, duplicates, distinct known brands and sellers, category count, mean/median/min/max price, mean discounts and rated scores, known review counts and parsing exceptions.
- Category Analysis: counts, average lower price, average reported discount, average rated score and summed known counts; horizontal bar chart.
- Format columns, freeze the header, add filters, calculate formulas and reconcile listing and category totals before saving `jumia_analysis.xlsx`.

The supplied CSV has 15,296 listings, 11 source fields, 295 current-price ranges, 165 original-price ranges, 160 "See More Offers" entries and 17 category labels. Repeated product IDs are retained; listing totals and distinct product IDs are separate. The review total combines reviews and verified ratings as reported at listing level, so it is not a count of unique reviewers.

### Testing

```bash
python -m unittest -v test_jumia_bot.py
```

The tests exercise the CSV parser, batching, raw data checks and formula construction without Excel. Live keyboard entry, Excel COM and recalculation require manual Windows testing. If the clipboard paste cannot be verified, use the explicit `--entry rows` fallback. No data is uploaded by the bot.

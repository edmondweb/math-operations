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

## Automated Jumia typing workflow (70 WPM)

The new `jumia_bot.py` types the CSV into a visible desktop Excel worksheet using individual Windows Unicode keyboard events. No raw dataset cells are filled by clipboard paste or direct COM value assignment. Excel COM is used to prepare and navigate the sheet, check entered data, save checkpoints, and perform the later mathematical analysis. The original generic GUI remains available separately.

### Windows setup

Install desktop Excel 2021 or Microsoft 365 and Python 3.10+. Copy the supplied `jumia.csv` into this repository directory (the full dataset is deliberately not published in this public repository).

```bash
python -m pip install -r requirements.txt
python jumia_bot.py jumia.csv
```

This opens a new Excel workbook. To use an already-open, unsaved blank workbook instead, run:

```bash
python jumia_bot.py jumia.csv --active
```

The active workbook must contain one blank sheet, to avoid overwriting existing data. Bring Excel to the foreground during the default 10-second grace period and leave it focused. The bot uses F2, individual Unicode character keystrokes, Tab and Enter, and targets 70 WPM (350 characters per minute; about 0.1714 seconds per character/key). It also types a literal-text prefix where needed to protect IDs and text from Excel's automatic interpretation.

The supplied CSV has 15,296 data records and 11 columns, totaling 168,267 cells including headers and approximately 2.5 million characters. Typing the raw characters alone takes about 119.3 hours at 70 WPM. Including text prefixes and navigation, expect about 143 hours of scheduled keystrokes, plus Excel overhead. This is not a quick bulk-import mode.

Six product-name cells in the actual CSV contain embedded CR/LF or Tab characters. These are entered via individually typed Excel text-construction formulas using CHAR(13), CHAR(10) or CHAR(9) so their evaluated cell values reproduce the exact original strings; other cells are entered as literal text. Formulas are not pasted or assigned through COM during raw data entry. Every block is verified against the original CSV before a checkpoint is saved. Any mismatch stops before analysis. Unicode events and Excel's text-entry behavior require Windows integration testing.

### Pause and resume

Hold F8 to stop, or switch away from Excel to trigger the foreground guard. Close the partial workbook WITHOUT saving unverified edits and restart with:

```bash
python jumia_bot.py jumia.csv --resume
```

The checkpoint `jumia_analysis.partial.xlsx` records the CSV SHA-256 and the number of verified rows in a hidden Bot Progress sheet. It is saved every 25 rows by default. The original CSV must remain unchanged. The last unverified rows are retyped from the saved checkpoint. A failed or interrupted analysis is also retried from the saved checkpoint; do not save the unsaved partial analysis. Choose a new output with `--output another.xlsx` if the final workbook already exists. Existing final files are never intentionally overwritten.

Options: `--focus-wait 20`, `--checkpoint-every 10`, `--wpm 70`. The default is 70 WPM. The keyboard guard checks Excel's foreground window before each keyboard event; do not interact with the worksheet while it runs.

### Operations (only after raw entry verification)

- Preserve the original 11 source columns and add Excel formulas for numeric EGP prices, percentages, ratings, reviews, savings and discount flags.
- Use the lower endpoint for price ranges, flag ranges, and leave unknown review counts blank. Zero ratings are excluded from average rated score.
- Generate listing counts, distinct IDs, duplicate counts, distinct brands and sellers, category count, mean/median/min/max prices, average discounts and ratings, known review counts, and parse exceptions.
- Create category statistics and a chart, format columns, freeze headers, add filters, and reconcile totals before saving `jumia_analysis.xlsx`.

The source CSV stays local. Price-range savings are indicative, and listing-level counts do not represent unique reviewers.

### Tests

```bash
python -m unittest -v test_jumia_bot.py
```

Tests cover the CSV parser, rate conversion, control-character formula generation and raw data comparison. Live Excel and keyboard typing must be tested on Windows. Start with a small copy of the CSV containing the same headers and a few rows, using a separate output filename.

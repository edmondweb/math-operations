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

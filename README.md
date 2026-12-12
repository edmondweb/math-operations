# Math Operations | Excel Typing Bot

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)
![Platform](https://img.shields.io/badge/Platform-Windows-0078D4)
![Excel](https://img.shields.io/badge/Microsoft_Excel-2021%2F365-217346)
![Typing speed](https://img.shields.io/badge/Typing_speed-70_WPM-blue)

A local Windows automation bot that types the Jumia product dataset into an open Microsoft Excel worksheet **character by character at 70 words per minute**, verifies the completed dataset, and then performs mathematical operations, descriptive statistics and category analysis.

Unlike bulk CSV imports, the Jumia workflow uses individual Windows keyboard events for source data entry. No clipboard paste or direct assignment of raw cell values is used. Excel COM handles worksheet preparation, navigation, verification, checkpoint saves and subsequent analytical operations.

## Features

- Visible cell-by-cell typing with Unicode support, F2, Tab and Enter.
- Configurable typing speed, defaulting to 70 WPM.
- Start in an already-open blank workbook or launch a new Excel instance.
- Foreground-window safety checks and an F8 stop control.
- Immediate row verification, up to two keyboard-only repairs of mismatched cells, and resumable checkpoints every 25 rows.
- Excel formulas for prices, discounts, ratings, reviews and savings.
- Descriptive statistics, category summaries and a chart.
- Local execution without an AI API, subscription or dataset upload.

## Workflow

```mermaid
flowchart TD
    A[Read Jumia CSV] --> B[Open or connect to blank Excel workbook]
    B --> C[Type headers and dataset at 70 WPM]
    C --> D[Verify rows and save checkpoint]
    D --> E{All source rows entered?}
    E -->|No| C
    E -->|Yes| F[Verify complete dataset]
    F --> G[Apply Excel formulas and mathematical operations]
    G --> H[Build summary and category chart]
    H --> I[Save jumia_analysis.xlsx]
```

## Requirements

| Component | Requirement |
| --- | --- |
| Operating system | Windows |
| Python | 3.10 or newer |
| Microsoft Excel | Desktop Excel 2021 or Microsoft 365 |
| Python dependency | pywin32 |
| Input | Original Jumia CSV file |

Excel Online, mobile Excel and non-Windows systems are not supported for live keyboard entry.

## Installation

Clone the repository and install the dependency:

```bash
git clone https://github.com/edmondweb/math-operations.git
cd math-operations
python -m pip install -r requirements.txt
```

Place your original `jumia.csv` file in the repository folder. The full dataset is not included in this public repository.

## Quick start

### 1. Type into an open Excel sheet (recommended)

Open Microsoft Excel and create a new, unsaved blank workbook containing exactly one worksheet. In Git Bash, PowerShell or Command Prompt, run:

```bash
python jumia_bot.py jumia.csv --active --wpm 70
```

Switch to the Excel window within 10 seconds and leave it in the foreground. The bot starts at A1, types the headers, enters the source fields one by one, advances across columns and proceeds through each row. Do not interact with Excel while typing is in progress.

The bot renames the worksheet to **Jumia Data** and creates a hidden progress worksheet. It refuses to use an existing populated or saved workbook in active mode.

### 2. Launch Excel automatically

```bash
python jumia_bot.py jumia.csv
```

This opens a separate visible Excel instance and a new workbook. The default rate is 70 WPM.

### 3. Stop and resume

Hold **F8** to stop. Losing Excel foreground focus also stops further keyboard input.

Close the partial workbook **without saving unverified changes**. Do not delete the checkpoint file. To resume:

```bash
python jumia_bot.py jumia.csv --resume --wpm 70
```

During entry, the bot temporarily disables available Excel AutoCorrect and AutoComplete settings, checks each row, and retypes only mismatched cells up to twice at the configured typing speed. Original settings are restored on normal or handled exit. Checkpoint verification remains strict.

The bot checks the SHA-256 fingerprint of the CSV and verifies the saved rows before continuing. Rows entered since the last saved checkpoint will be retyped. Keep the original CSV unchanged. If analysis was interrupted, resume from the saved raw-data checkpoint without saving partial analytical edits.

## Command-line options

| Option | Default | Description |
| --- | --- | --- |
| CSV path (positional) | Required | Path to the original dataset |
| `--active` | Off | Use an already-open, unsaved blank workbook |
| `--wpm` | 70 | Target typing rate, 1–300 WPM |
| `--focus-wait` | 10 | Seconds to switch to Excel, 0–60 |
| `--checkpoint-every` | 25 | Verified rows per checkpoint, 1–1,000 |
| `--resume` | Off | Continue from a saved partial workbook |
| `--output` | jumia_analysis.xlsx | New .xlsx output path |

The active and resume options cannot be combined. If an output already exists, choose a new filename; if its partial checkpoint exists, use resume with the same output path.

```bash
python jumia_bot.py jumia.csv --active --focus-wait 20 --checkpoint-every 10 --output analysis.xlsx
python jumia_bot.py jumia.csv --resume --output analysis.xlsx
```

## Dataset

The supplied Jumia dataset contains 15,296 product listings and 11 source columns, or 168,267 cells including the header.

| Column | Source field |
| --- | --- |
| A | Product ID |
| B | Product Name |
| C | Brand |
| D | Current Price |
| E | Original Price |
| F | Discount |
| G | Rating |
| H | Reviews |
| I | Stock Status |
| J | SellerInfo |
| K | CATEGORY |

All raw values are verified against the original CSV. Text prefixes preserve identifiers, number-like strings and formula-looking text. Six product-name cells in the supplied CSV contain embedded tabs or line breaks; these are entered through individually typed Excel CHAR expressions rather than paste or direct value assignment, so the evaluated text can match the source.

## Typing speed and runtime

| Metric | Value |
| --- | --- |
| Default speed | 70 WPM |
| Standard word length | 5 characters |
| Target characters per minute | 350 |
| Delay per character/navigation key | Approximately 0.1714 seconds |
| Source text | Approximately 2.5 million characters |
| Estimated text-only typing time | 119 hours |
| Estimated paced keystroke time including prefixes and navigation | 143 hours |

These are estimates, not measured completion times. Excel processing, navigation, verification and saves add overhead. The bot prints its own remaining-keystroke estimate at launch. Multi-session operation is recommended for this dataset.

## Mathematical operations

Analysis starts only after all raw rows have been entered and verified. Excel formulas and COM automation are used in this second stage.

| Operation | Excel calculation |
| --- | --- |
| Convert text to numeric values | NUMBERVALUE, SUBSTITUTE, TRIM |
| Estimated price savings | Original lower price minus current lower price |
| Calculated discount | Savings divided by original lower price |
| Product listing count | COUNTA |
| Distinct products, brands and sellers | UNIQUE, FILTER, ROWS |
| Average and median price | AVERAGE, MEDIAN |
| Minimum and maximum price | MIN, MAX |
| Total known reviews and ratings counts | SUM |
| Average rated score | AVERAGEIF |
| Discounted and available listings | COUNTIF |
| Category-level statistics | COUNTIF, AVERAGEIF, AVERAGEIFS, SUMIF |

Prices are denominated in EGP. For price ranges the lower endpoint is used and ranges are flagged. Unknown review counts such as See More Offers remain blank. Zero ratings are excluded from average rated scores. Duplicate IDs are retained as listings; distinct product counts are calculated separately. Estimated savings are indicative, not guaranteed SKU-level savings. Aggregated review counts are not unique reviewer counts.

## Output

| Worksheet | Contents |
| --- | --- |
| Jumia Data | Original 11 columns and 10 derived columns (L:U) |
| Summary | Descriptive statistics, product and brand counts, discounts and data-quality indicators |
| Category Analysis | Category counts, average prices, ratings, discounts, review totals and a chart |
| Bot Progress (hidden) | CSV fingerprint and verified-row checkpoint |

The default final file is `jumia_analysis.xlsx`. The checkpoint file `jumia_analysis.partial.xlsx` remains after completion. The source CSV is never edited.

## Repository structure

```text
math-operations/
├── jumia_bot.py          # Main typing and analysis workflow
├── keyboard_entry.py     # Paced Windows keyboard events
├── test_jumia_bot.py     # Jumia workflow regression tests
├── excel_bot.py          # Separate generic Excel GUI and calculator
├── test_excel_bot.py     # Generic bot tests
├── requirements.txt     # Python dependency
├── start_bot.bat         # Generic GUI launcher
└── README.md
```

## Testing and troubleshooting

```bash
python -m unittest -v test_jumia_bot.py
python -m unittest -v test_excel_bot.py
```

The Jumia tests cover CSV parsing, rate conversion, literal text, control-character formulas, keyboard event order, raw comparisons and formula construction. Live Excel keyboard integration requires Windows testing; successful full-dataset execution has not yet been verified. Start with a small CSV copy containing the same headers and a few records, with a separate output filename.

| Issue | Action |
| --- | --- |
| Excel is not in the foreground | Close without saving unverified changes and resume; allow more focus-wait time |
| Active workbook rejected | Open a new unsaved workbook with one blank worksheet |
| Partial workbook is locked | Close the previously opened workbook before resuming |
| Raw verification fails | Read the exact cell address, expected value and actual value printed in the terminal; after two failed keyboard retries, close without saving and resume |
| CSV fingerprint differs | Use the original unchanged CSV or a new output path |
| pywin32 missing | Run the installation command again |

## Optional generic Excel GUI

The original `excel_bot.py` and `start_bot.bat` remain available for manual calculator commands, direct COM dataset entry and formula editing. This is a separate workflow; it does **not** implement the 70 WPM character-by-character typing behavior.

```bash
python excel_bot.py
```

Example commands: `calc 25*12`, `calc average(10,20,30)`, `calc sqrt(144)`, `set A1 Revenue`, `formula C2 = A2*B2`, `fill C2:C10 = A2*B2`, `go C10`, and `clear A2:C10`. The GUI prompts before sheet-changing commands. Make a backup before editing existing workbooks; COM operations may not be undoable.

## Safety and privacy

Keep Excel focused, do not type or click during automated entry, and use F8 to stop. The foreground guard reduces the chance of typing into another application. Use a blank workbook and an unused output filename. The dataset is processed locally and not sent to a cloud service.

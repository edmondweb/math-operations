"""Enter Jumia CSV in visible Excel, verify raw data, then calculate.
Requires Windows desktop Excel 2021/365 and pywin32. No network services.
"""
import argparse
import csv
from contextlib import contextmanager
import hashlib
import os
import time
from pathlib import Path
from keyboard_entry import Keyboard, DEFAULT_WPM, character_interval, control_formula, cell_text

HEADERS = ("Product ID", "Product Name", "Brand", "Current Price",
           "Original Price", "Discount", "Rating", "Reviews", "Stock Status",
           "SellerInfo", "CATEGORY")
DERIVED = ("Current price lower (EGP)", "Original price lower (EGP)",
           "Reported discount", "Rating numeric", "Review count",
           "Estimated savings (EGP)", "Calculated discount",
           "Current price range", "Original price range", "Review count missing")

def read_data(path):
    with open(path, encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle))
    if not rows or tuple(rows[0]) != HEADERS:
        raise ValueError("Unexpected Jumia CSV headers or column order")
    if len(rows) < 2 or len(rows) > 1048576:
        raise ValueError("Dataset must fit Excel and contain records")
    for i, row in enumerate(rows, 1):
        if len(row) != len(HEADERS) or any(len(v) > 32767 or "\x00" in v for v in row):
            raise ValueError(f"Invalid CSV record {i}")
    return rows

def raw_equal(actual, expected):
    return actual is not None and tuple(tuple("" if v is None else v for v in row)
                                       for row in actual) == tuple(map(tuple, expected))

def cell_mismatches(actual, expected, first=1):
    """Return exact cell coordinates and values, keeping whitespace and types."""
    if actual is None or len(actual) != len(expected):
        raise RuntimeError("Excel returned an unexpected range shape")
    result = []
    for i, (got, want) in enumerate(zip(actual, expected), first):
        if len(got) != len(want):
            raise RuntimeError(f"Excel returned an unexpected range width at row {i}")
        for j, (a, b) in enumerate(zip(got, want), 1):
            if ("" if a is None else a) != b:
                result.append((i, j, b, a))
    return result

def mismatch_message(mismatches):
    return "; ".join(
        f"{chr(64+j)}{i} ({HEADERS[j-1]}): expected {want!r}, got {got!r}"
        for i, j, want, got in mismatches[:5]
    )

@contextmanager
def typing_settings(app):
    """Temporarily suppress Excel's automatic text changes; restore on exit."""
    saved = []
    try:
        targets = [(app, "EnableAutoComplete")]
        try:
            ac = app.AutoCorrect
            targets += [(ac, attr) for attr in (
                "ReplaceText", "CorrectSentenceCap", "CorrectTwoInitialCaps",
                "CorrectDays", "CorrectCapsLock")]
        except Exception:
            print("Warning: AutoCorrect settings unavailable.", flush=True)
        for obj, attr in targets:
            try:
                before = getattr(obj, attr)
                setattr(obj, attr, False)
                saved.append((obj, attr, before))
            except Exception:
                print(f"Warning: could not disable {attr}.", flush=True)
        yield
    finally:
        for obj, attr, before in reversed(saved):
            try:
                setattr(obj, attr, before)
            except Exception:
                print(f"Warning: restore Excel setting {attr} manually.", flush=True)

def repair_row(sheet, keyboard, row, index, attempts=2):
    """Verify after each row and retype only mismatching cells, never paste."""
    target = sheet.Range(sheet.Cells(index, 1), sheet.Cells(index, len(row)))
    for attempt in range(attempts+1):
        keyboard.check()
        mismatches = cell_mismatches(target.Value2, [row], index)
        if not mismatches:
            return
        message = mismatch_message(mismatches)
        if attempt == attempts:
            raise RuntimeError("Raw verification failed after keyboard retries: " + message)
        print(f"Keyboard retry {attempt+1}/{attempts}: {message}", flush=True)
        for i, j, want, got in mismatches:
            keyboard.check()
            sheet.Cells(i, j).Select()
            keyboard.key(0x2E)  # Delete before F2: never append to old text.
            if want:
                keyboard.key(0x71)
                keyboard.type_text(cell_text(want))
            keyboard.key(0x0D)
    raise AssertionError("Unreachable")

def formulas(row=2):
    def price(col):
        cell = f"{col}{row}"
        return (f'=IFERROR(NUMBERVALUE(TRIM(SUBSTITUTE(LEFT({cell},'
                f'FIND(" - ",{cell}&" - ")-1),"EGP","")),".",","),"")')
    h = f'H{row}'
    review = f'TRIM(SUBSTITUTE({h},"(",""))'
    return (
        price("D"), price("E"),
        f'=IFERROR(NUMBERVALUE(SUBSTITUTE(F{row},"%",""),".",",")/100,"")',
        f'=IFERROR(NUMBERVALUE(G{row},".",","),"")',
        f'=IFERROR(NUMBERVALUE(LEFT({review},FIND(" ",{review}&" ")-1),".",","),"")',
        f'=IF(COUNT(L{row}:M{row})=2,M{row}-L{row},"")',
        f'=IF(COUNT(L{row}:M{row})<2,"",IF(M{row}>0,Q{row}/M{row},""))',
        f'=ISNUMBER(SEARCH(" - ",D{row}))',
        f'=ISNUMBER(SEARCH(" - ",E{row}))',
        f'=NOT(ISNUMBER(P{row}))',
    )

def verify_rows(sheet, rows, first=1):
    target = sheet.Range(sheet.Cells(first, 1), sheet.Cells(first+len(rows)-1, 11))
    if not raw_equal(target.Value2, rows):
        raise RuntimeError("Raw verification failed: " + mismatch_message(
            cell_mismatches(target.Value2, rows, first)))
    # Only explicitly generated control-character formulas are permitted.
    if target.HasFormula != False:
        expected = {(i, j): control_formula(v)
                    for i, row in enumerate(rows, first)
                    for j, v in enumerate(row, 1) if control_formula(v)}
        if not expected:
            raise RuntimeError("Unexpected formula in raw input")
        for i, row in enumerate(rows, first):
            row_range = sheet.Range(sheet.Cells(i, 1), sheet.Cells(i, 11))
            if row_range.HasFormula == False:
                if any((i,j) in expected for j in range(1,12)):
                    raise RuntimeError("Control-character formula missing")
                continue
            for j in range(1,12):
                cell = sheet.Cells(i,j)
                formula = expected.get((i,j))
                if bool(cell.HasFormula) != bool(formula):
                    raise RuntimeError(f"Unexpected raw formula at row {i}, column {j}")
                if formula and str(cell.Formula) != formula:
                    raise RuntimeError(f"Control formula differs at row {i}, column {j}")

def enter_data(app, book, sheet, progress, rows, completed, wpm, checkpoint_every, focus_wait):
    # COM prepares formatting/navigation, never writes raw cell values.
    sheet.Activate()
    if completed < len(rows):
        sheet.Range(sheet.Cells(completed+1, 1), sheet.Cells(len(rows), 11)).NumberFormat = "@"
        for i, row in enumerate(rows[completed:], completed+1):
            for j, value in enumerate(row, 1):
                if control_formula(value):
                    sheet.Cells(i,j).NumberFormat = "General"
    keyboard = Keyboard(app.Hwnd, wpm)
    if completed < len(rows):
        sheet.Cells(completed+1, 1).Select()
        print(f"Switch to the Excel window within {focus_wait:g} seconds. "
              "Hold F8 to stop safely at the last saved checkpoint.", flush=True)
        time.sleep(focus_wait)
    for i in range(completed+1, len(rows)+1):
        keyboard.check()
        sheet.Cells(i, 1).Select()
        keyboard.type_row(rows[i-1])
        repair_row(sheet, keyboard, rows[i-1], i)
        if i % checkpoint_every == 0 or i == len(rows):
            verify_rows(sheet, rows[completed:i], completed+1)
            progress.Range("B2").Value2 = i
            book.Save()
            completed = i
            print(f"Verified and saved {i:,}/{len(rows):,} rows (including header)", flush=True)
    verify_rows(sheet, rows)
    print("All raw entries verified. Starting mathematical operations.", flush=True)

def header_style(sheet, address):
    r = sheet.Range(address)
    r.Font.Bold = True
    r.Interior.Color = 0x614522
    r.Font.Color = 0xFFFFFF
    r.RowHeight = 25

def analyze(app, book, data, rows):
    last = len(rows)
    data.Range("L1:U1").Value2 = (DERIVED,)
    data.Range(f"L2:U{last}").NumberFormat = "General"
    data.Range("L2:U2").Formula = (formulas(),)
    data.Range(f"L2:U{last}").FillDown()
    for col in ("L", "M", "Q"):
        data.Range(f"{col}2:{col}{last}").NumberFormat = '#,##0.00'
    for col in ("N", "R"):
        data.Range(f"{col}2:{col}{last}").NumberFormat = '0.0%'
    data.Range(f"O2:O{last}").NumberFormat = '0.0'
    data.Range(f"P2:P{last}").NumberFormat = '#,##0'
    header_style(data, "A1:U1")
    data.Range(f"A1:U{last}").AutoFilter()
    data.Columns("A:U").ColumnWidth = 20
    data.Columns("B:B").ColumnWidth = 48
    data.Columns("L:U").ColumnWidth = 25
    data.Range("L1:U1").WrapText = True
    data.Rows(1).RowHeight = 38
    data.Activate()
    data.Range("A2").Select()
    app.ActiveWindow.FreezePanes = True

    summary = book.Worksheets.Add(After=data)
    summary.Name = "Summary"
    summary.Range("A1:B1").Value2 = (("Metric", "Value"),)
    def rng(col):
        return f"'Jumia Data'!{col}2:{col}{last}"
    a,b,c,d,e,f,g,h,i,j,k,l,m,n,o,p,q,r,s,t,u = [rng(x) for x in "ABCDEFGHIJKLMNOPQRSTU"]
    metrics = [
        ("Product listings", f"=COUNTA({a})"),
        ("Distinct product IDs", f'=ROWS(UNIQUE(FILTER({a},{a}<>"")))'),
        ("Duplicate ID listings", "=B2-B3"),
        ("Known brands (distinct)", f'=IFERROR(ROWS(UNIQUE(FILTER({c},({c}<>"")*({c}<>"Unknown Brand")))),0)'),
        ("Distinct sellers", f'=ROWS(UNIQUE(FILTER({j},{j}<>"")))'),
        ("Categories", f'=ROWS(UNIQUE(FILTER({k},{k}<>"")))'),
        ("Average current lower price (EGP)", f'=IFERROR(AVERAGE({l}),"")'),
        ("Median current lower price (EGP)", f'=IFERROR(MEDIAN({l}),"")'),
        ("Minimum current lower price (EGP)", f'=IF(COUNT({l}),MIN({l}),"")'),
        ("Maximum current lower price (EGP)", f'=IF(COUNT({l}),MAX({l}),"")'),
        ("Average original lower price (EGP)", f'=IFERROR(AVERAGE({m}),"")'),
        ("Average reported discount", f'=IFERROR(AVERAGE({n}),"")'),
        ("Average rating (rated listings)", f'=IFERROR(AVERAGEIF({o},">0"),"")'),
        ("Known review/rating count (listing sum)", f'=SUM({p})'),
        ("Discounted listings (reported)", f'=COUNTIF({n},">0")'),
        ("Available listings", f'=COUNTIF({i},"Available")'),
        ("Current price ranges", f'=COUNTIF({s},TRUE)'),
        ("Original price ranges", f'=COUNTIF({t},TRUE)'),
        ("Missing review/rating counts", f'=COUNTIF({u},TRUE)'),
        ("Current price parse failures", f'=B2-COUNT({l})'),
        ("Original price parse failures", f'=B2-COUNT({m})'),
    ]
    for index, (label, formula) in enumerate(metrics, 2):
        summary.Cells(index, 1).Value2 = label
        summary.Cells(index, 2).Formula2 = formula
    summary.Range("B8:B12").NumberFormat = '#,##0.00'
    summary.Range("B13").NumberFormat = '0.0%'
    summary.Range("B14").NumberFormat = '0.00'
    summary.Columns("A:A").ColumnWidth = 48
    summary.Columns("B:B").ColumnWidth = 22
    header_style(summary, "A1:B1")
    notes = [
        ("Interpretation", "Prices are EGP. Ranges use the lower endpoint, not the midpoint."),
        ("Review counts", "Includes verified rating counts; See More Offers is unknown, not zero."),
        ("Ratings", "Zero ratings excluded from average; duplicate IDs retained as listings."),
        ("Savings", "Original lower endpoint minus current lower endpoint; indicative only."),
        ("Reported discount", "Source percentage; calculated discount may differ."),
    ]
    summary.Range("D1:E5").Value2 = tuple(notes)
    summary.Columns("D:D").ColumnWidth = 23
    summary.Columns("E:E").ColumnWidth = 65
    summary.Range("E1:E5").WrapText = True
    summary.Range("D1:E5").Rows.AutoFit()

    category = book.Worksheets.Add(After=summary)
    category.Name = "Category Analysis"
    category.Range("A1:F1").Value2 = (("Category","Listings","Avg current price (EGP)",
                                      "Avg reported discount","Avg rated score","Known review count"),)
    categories = sorted({row[10] for row in rows[1:] if row[10]})
    for index, name in enumerate(categories, 2):
        category.Cells(index, 1).NumberFormat = "@"
        category.Cells(index, 1).Value2 = "'" + name
        # Escape wildcard characters so labels are matched literally.
        key = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A{index},"~","~~"),"*","~*"),"?","~?")'
        category.Range(f"B{index}:F{index}").Formula = ((
            f'=COUNTIF({k},{key})',
            f'=IFERROR(AVERAGEIF({k},{key},{l}),"")',
            f'=IFERROR(AVERAGEIF({k},{key},{n}),"")',
            f'=IFERROR(AVERAGEIFS({o},{k},{key},{o},">0"),"")',
            f'=SUMIF({k},{key},{p})'),)
    category.Columns("A:F").ColumnWidth = 24
    category.Range("C1:F1").WrapText = True
    category.Rows(1).RowHeight = 34
    category.Range(f"C2:C{len(categories)+1}").NumberFormat = '#,##0.00'
    category.Range(f"D2:D{len(categories)+1}").NumberFormat = '0.0%'
    category.Range(f"E2:E{len(categories)+1}").NumberFormat = '0.00'
    header_style(category, "A1:F1")
    category.Rows(1).RowHeight = 34
    chart = category.ChartObjects().Add(20, (len(categories)+3)*17, 680, 340).Chart
    chart.ChartType = 57  # clustered horizontal bar
    chart.SetSourceData(category.Range(f"A1:B{len(categories)+1}"))
    chart.HasTitle = True
    chart.ChartTitle.Text = "Product listings by category"
    app.Calculate()
    if summary.Range("B2").Value2 != last-1:
        raise RuntimeError("Summary listing count does not reconcile with the CSV")
    if category.Range(f"B2:B{len(categories)+1}").Value2 and sum(
            value[0] for value in category.Range(f"B2:B{len(categories)+1}").Value2) != last-1:
        raise RuntimeError("Category counts do not reconcile with the CSV")
    summary.Activate()

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", type=Path, help="Path to the original jumia.csv")
    parser.add_argument("--output", type=Path, default=Path("jumia_analysis.xlsx"))
    parser.add_argument("--wpm", type=float, default=DEFAULT_WPM)
    parser.add_argument("--focus-wait", type=float, default=10)
    parser.add_argument("--checkpoint-every", type=int, default=25)
    parser.add_argument("--resume", action="store_true")
    parser.add_argument("--active", action="store_true", help="Type into an already open, unsaved blank Excel workbook")
    args = parser.parse_args()
    if not 1 <= args.wpm <= 300 or not 1 <= args.checkpoint_every <= 1000 or not 0 <= args.focus_wait <= 60:
        parser.error("WPM must be 1..300, checkpoint rows 1..1000, focus wait 0..60")
    if args.output.suffix.lower() != ".xlsx" or args.output.exists():
        parser.error("Choose a new .xlsx output path; existing files are never overwritten")
    rows = read_data(args.csv)
    if os.name != "nt":
        parser.error("Windows desktop Excel is required for live entry")
    import win32com.client
    output = args.output.resolve()
    partial = output.with_name(output.stem + ".partial.xlsx")
    digest = hashlib.sha256(args.csv.read_bytes()).hexdigest()
    if args.active and args.resume:
        parser.error("--active and --resume cannot be combined")
    if partial.exists() != args.resume:
        parser.error("Use --resume for an existing partial workbook; otherwise choose a new output path")
    if args.active:
        app = win32com.client.GetActiveObject("Excel.Application")
        book = app.ActiveWorkbook
        if book is None or book.Path or book.Worksheets.Count != 1:
            parser.error("--active requires one unsaved, blank Excel worksheet")
        active = book.ActiveSheet
        if active.UsedRange.Count != 1 or active.Range("A1").Value2 is not None:
            parser.error("Active worksheet is not blank; existing data will not be overwritten")
    else:
        app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = True
    if args.resume:
        book = app.Workbooks.Open(str(partial), UpdateLinks=0, ReadOnly=False)
        if book.ReadOnly:
            raise RuntimeError("Close the previous partial workbook before resuming")
        data = book.Worksheets("Jumia Data")
        progress = book.Worksheets("Bot Progress")
        if progress.Range("B1").Value2 != digest:
            raise RuntimeError("CSV has changed; cannot resume")
        completed = int(progress.Range("B2").Value2)
        if not 0 <= completed <= len(rows):
            raise RuntimeError("Invalid checkpoint")
        if completed:
            verify_rows(data, rows[:completed])
    else:
        if not args.active:
            book = app.Workbooks.Add()
        data = book.Worksheets(1)
        data.Name = "Jumia Data"
        progress = book.Worksheets.Add(After=data)
        progress.Name = "Bot Progress"
        progress.Range("A1:B2").Value2 = (("CSV SHA256", digest), ("Verified rows", 0))
        data.Activate()
        progress.Visible = 0
        completed = 0
        book.SaveAs(str(partial), FileFormat=51)
    remaining = rows[completed:]
    keys = sum(len(cell_text(v))+2 for row in remaining for v in row)
    print(f"{len(remaining):,} rows remaining; {args.wpm:g} WPM. "
          f"Keystroke-only estimate: {keys*character_interval(args.wpm)/3600:.1f} hours, "
          "plus Excel and checkpoint overhead.", flush=True)
    try:
        with typing_settings(app):
            enter_data(app, book, data, progress, rows, completed, args.wpm,
                       args.checkpoint_every, args.focus_wait)
        analyze(app, book, data, rows)
        if output.exists():
            raise RuntimeError("Output now exists; refusing to overwrite it")
        book.SaveAs(str(output), FileFormat=51)
        print(f"Saved {output}. The checkpoint copy remains at {partial}.", flush=True)
    except (KeyboardInterrupt, RuntimeError) as error:
        print(f"Stopped: {error}. Close the partial workbook WITHOUT saving any "
              "unverified changes, then rerun with --resume.", flush=True)
        raise SystemExit(1) from error

if __name__ == "__main__":
    main()

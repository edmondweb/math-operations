"""Enter Jumia CSV in visible Excel, verify raw data, then calculate.
Requires Windows desktop Excel 2021/365 and pywin32. No network services.
"""
import argparse
import csv
import os
import time
from pathlib import Path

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

def keyboard_safe(row):
    # Excel's clipboard parser handles plain TSV reliably; route complex
    # cells to literal COM entry, preserving embedded quotes and newlines.
    return not any(any(c in v for c in '\t\r\n"') or
                   v.startswith(("=", "+", "-", "@", "'")) or
                   v != v.strip() for v in row)

def entry_batches(rows, size, keyboard):
    start = 0
    while start < len(rows):
        use_keys = keyboard and keyboard_safe(rows[start])
        end = start + 1
        while end < len(rows) and end-start < size and (
                keyboard and keyboard_safe(rows[end])) == use_keys:
            end += 1
        yield start+1, rows[start:end], use_keys
        start = end

def raw_equal(actual, expected):
    return actual is not None and tuple(tuple("" if v is None else v for v in row)
                                       for row in actual) == tuple(map(tuple, expected))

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

def clipboard_text(value):
    import win32clipboard as clip
    import win32con
    for attempt in range(10):
        try:
            clip.OpenClipboard()
        except Exception:
            if attempt == 9:
                raise
            time.sleep(.05)
        else:
            break
    try:
        clip.EmptyClipboard()
        clip.SetClipboardData(win32con.CF_UNICODETEXT, value)
    finally:
        clip.CloseClipboard()

def verify_range(target, expected):
    if not raw_equal(target.Value2, expected) or target.HasFormula != False:
        raise RuntimeError("Raw data verification failed; stopped before analysis. "
                           "Do not use this partial workbook. Retry with --entry rows.")

def enter_data(app, sheet, rows, entry, batch_size, delay):
    import win32gui
    import win32process
    sheet.Activate()
    sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), 11)).NumberFormat = "@"
    keyboard_rows = 0
    direct_rows = 0
    for first, batch, use_keys in entry_batches(rows, batch_size, entry == "keyboard"):
        target = sheet.Range(sheet.Cells(first, 1), sheet.Cells(first+len(batch)-1, 11))
        sheet.Cells(first, 1).Select()
        if use_keys:
            # Confirm Excel is in the foreground before sending a keystroke.
            app_pid = win32process.GetWindowThreadProcessId(int(app.Hwnd))[1]
            foreground_pid = win32process.GetWindowThreadProcessId(win32gui.GetForegroundWindow())[1]
            if app_pid != foreground_pid:
                raise RuntimeError("Excel lost keyboard focus. Restart and keep Excel in front.")
            clipboard_text("\r\n".join("\t".join(row) for row in batch))
            app.SendKeys("^v", True)
            # Excel clipboard paste can finish after SendKeys returns.
            for _ in range(50):
                if raw_equal(target.Value2, batch):
                    break
                time.sleep(.1)
            keyboard_rows += len(batch)
        else:
            # Apostrophe forces literal text, including formula-looking values.
            target.Value2 = tuple(tuple("'" + value if value else "" for value in row)
                                  for row in batch)
            direct_rows += len(batch)
        verify_range(target, batch)
        if first == 1 or first // 500 != (first+len(batch)) // 500 or first+len(batch)-1 == len(rows):
            print(f"Entered and checked {first+len(batch)-1:,}/{len(rows):,} rows", flush=True)
        time.sleep(delay)
    verify_range(sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), 11)), rows)
    print(f"Entry complete: {keyboard_rows:,} keyboard rows; {direct_rows:,} direct rows. "
          "Starting Excel formulas.", flush=True)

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
    parser.add_argument("--entry", choices=("keyboard","rows"), default="keyboard",
                        help="Keyboard clipboard paste, or visible direct Excel row batches")
    parser.add_argument("--focus-wait", type=float, default=5, help="Seconds to switch focus to Excel")
    parser.add_argument("--batch-size", type=int, default=25)
    parser.add_argument("--delay", type=float, default=.12, help="Seconds between batches")
    args = parser.parse_args()
    if not 1 <= args.batch_size <= 1000 or not 0 <= args.delay <= 60 or not 0 <= args.focus_wait <= 60:
        parser.error("Batch size must be 1..1000 and delay 0..60")
    if args.output.suffix.lower() != ".xlsx" or args.output.exists():
        parser.error("Choose a new .xlsx output path; existing files are never overwritten")
    rows = read_data(args.csv)
    if os.name != "nt":
        parser.error("Windows desktop Excel is required for live entry")
    import win32com.client
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = True
    book = app.Workbooks.Add()
    data = book.Worksheets(1)
    data.Name = "Jumia Data"
    print(f"Loaded {len(rows)-1:,} listings. Keep the new Excel window in front "
          "during keyboard entry. Ctrl+C in the terminal stops the workflow.", flush=True)
    if args.entry == "keyboard":
        time.sleep(args.focus_wait)
    enter_data(app, data, rows, args.entry, args.batch_size, args.delay)
    analyze(app, book, data, rows)
    book.SaveAs(str(args.output.resolve()), FileFormat=51)
    print(f"Saved {args.output.resolve()}", flush=True)

if __name__ == "__main__":
    main()

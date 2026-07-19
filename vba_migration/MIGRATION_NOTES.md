# VBA → Python Migration Notes

`legacy_report.bas` is a typical decade-old reporting macro: it loops over a
`RawData` sheet, skips junk rows, aggregates units/revenue by month into
`Scripting.Dictionary` objects, then writes and formats a `Report` sheet.
`migrated.py` reproduces it 1:1 in Python with openpyxl.

## Why migrate

| Pain in the VBA version | After migration |
|---|---|
| Needs Excel installed and open; breaks on servers/Macs/cloud | Headless — runs anywhere Python runs, incl. scheduled jobs and CI |
| `On Error GoTo` swallows the real failure into a MsgBox | Real exceptions with tracebacks; scriptable exit codes |
| Untestable — logic is welded to sheet access | `aggregate_months()` is a pure function with unit-testable inputs |
| Copy-pasted into each workbook; versions drift | One script in version control, runs against any workbook |
| `MsgBox` blocks unattended runs | Prints to stdout; safe in automation |

## Construct-by-construct mapping

| VBA | Python equivalent |
|---|---|
| `ThisWorkbook.Sheets("RawData")` | `wb["RawData"]` (`openpyxl.load_workbook`) |
| `Cells(Rows.Count, "A").End(xlUp).Row` + `For r = 2 To lastRow` | `ws.iter_rows(min_row=2, values_only=True)` — no last-row hunting needed |
| `Scripting.Dictionary` (`dictRev`, `dictQty`) | one `dict[str, MonthTotals]` (dataclass holds both totals) |
| `IsDate(...)` / `CDate(...)` | `_coerce_date()` — handles real datetimes and 3 string formats |
| `Val(Replace(Replace(s,"$",""),",",""))` | `_coerce_price()` — same strip-and-parse, explicit fallback to 0.0 |
| `Format(d, "yyyy-mm")` | `d.strftime("%Y-%m")` |
| `GoTo NextRow` skip pattern | `continue` |
| `Sheets(RPT).Delete` / `Sheets.Add` | `del wb["Report"]` / `wb.create_sheet("Report")` |
| `.Font.Bold` / `.Interior.Color = RGB(31,78,121)` | `Font(bold=True)` / `PatternFill("solid", fgColor="1F4E79")` |
| `.NumberFormat = "$#,##0.00"` | `cell.number_format = "$#,##0.00"` |
| `.Formula = "=SUM(C4:C…)"` | write the formula string as the cell value — Excel evaluates on open |
| `Borders(xlEdgeTop).LineStyle = xlDouble` | `Border(top=Side(style="double"))` |
| `Columns("A:C").AutoFit` | `column_dimensions[...].width = 14` (openpyxl can't measure rendered text; fixed width is the standard substitute) |
| `Application.ScreenUpdating = False` | not needed — nothing renders |
| `MsgBox "Report built..."` | `print(...)` |

## Behavior notes

- Skip rules are preserved exactly: bad/missing date, blank product,
  `qty <= 0`, `price <= 0` are silently skipped, same as the macro.
- One intentional improvement: months are written **sorted**. The macro
  emitted them in `Dictionary` insertion order (first-seen order of the raw
  data). Delete the `sorted()` if bug-for-bug fidelity is required.
- The grand total stays a live `=SUM()` formula, as in the original, so it
  keeps recalculating if someone edits the sheet.

## Try it

```
python migrated.py path\to\workbook.xlsx --out monthly_report.xlsx
```

The workbook needs a `RawData` sheet with headers
`OrderID | Date | Region | Product | Qty | UnitPrice` in row 1.

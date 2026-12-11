# Excel VBA Reporting Toolkit

Six VBA modules that turn a Monday-morning reporting routine into one button: combine a folder of weekly files, check the data, build the weekly fill-rate report, refresh queries, and send each DC its own file through an Outlook draft. Sample files and a template workbook are included.

![Weekly report](images/weekly_report.png)

## The problem

Every Monday an analyst downloads a CSV per week, pastes them together, scans for bad rows by eye, rebuilds a pivot, saves a copy per DC and writes the same email three times. It takes about an hour, and a duplicate line or a typo in a quantity can go out unnoticed.

## What the toolkit does

| Module | Entry point | What it does |
|:--|:--|:--|
| `modUtilities` | | Fast mode on and off, last row, sheet lookup, header lookup, folder picker and a Log sheet every macro writes to |
| `modCombineFiles` | `CombineFolder` | Stacks every CSV and Excel file in a folder onto the Data sheet, keeps one header and adds a SourceFile column. Reads each file in one block, not cell by cell |
| `modDataChecks` | `RunDataChecks` | Lists blank or duplicate line IDs, blank DCs, bad or out-of-window dates, non-numeric or negative quantities and shipped-more-than-ordered on an Issues sheet, each with a link to the cell |
| `modWeeklyReport` | `BuildWeeklyReport` | Unit fill rate by week and DC plus a network total, leaving out every row on the Issues sheet, with red and green against a 97% target and a line chart |
| `modExportByDC` | `ExportByDC` | Saves one workbook per DC and a PDF of the report, then opens an Outlook draft per DC with both attached. It never sends: each draft opens for review |
| `modRefresh` | `RefreshEverything`, `RunWeeklyProcess` | Refreshes Power Query connections and pivots, or runs combine, checks and report in order and asks before reporting on data with issues |

Every macro turns screen updating and calculation back on in its error path, and writes what it did to the Log sheet.

## Try it

1. Open `samples/ReportingToolkit_Template.xlsx` and save it as `.xlsm`.
2. Press Alt+F11, then File > Import File, and import each `.bas` file in `vba/`, starting with `modUtilities.bas`.
3. Press Alt+F8, run `RunWeeklyProcess` and pick the `samples/input` folder.
4. Optionally run `ExportByDC`. The Contacts sheet uses example.com addresses, so change them first.

The sample has six weekly files with seven planted problems. The checks should list exactly these:

| Row | Problem |
|--:|:--|
| 486 | Blank DC |
| 941 | Duplicate OrderLineID (first on row 481) |
| 945 | Negative QtyOrdered |
| 945 | Shipped more than ordered |
| 946 | Shipped more than ordered |
| 2014 | QtyShipped is not a number |
| 2015 | ShipDate outside the reporting window |

The weekly report should match `samples/expected/weekly_report.csv`: DC03 drops from 99.5% to 93.6% and ends at 94.5%, below the 97% target, while DC01 and DC02 stay above it in the last week.

## How it is tested

Excel isn't available where this repo was built, so the macros themselves have not been run here. Two things stand in for that:

- **A Python reference** (`reference/toolkit_reference.py`) applies the same rules as the macros (combine, every data check, Saturday week ending, fill rate with flagged rows left out) and writes the expected outputs in `samples/expected/`.
- **Tests** (`tests/test_toolkit.py`, 10 tests) check those rules and check the VBA source itself: every module is named and uses Option Explicit, Sub, Function and With blocks are balanced, every helper that is called is defined, every error path restores Excel's settings, and no macro calls `.Send`.

Run the macros on the samples and compare the Issues and Weekly Report sheets with `samples/expected/` to confirm them in Excel.

```bash
pip install -r requirements.txt
python reference/make_samples.py       # samples/input and the template workbook
python reference/toolkit_reference.py  # samples/expected
python reference/make_chart.py         # images/
pytest
```

## Repository layout

```
vba/         the six modules (.bas), ready to import
samples/     template workbook, six weekly input files, expected outputs
reference/   Python version of the rules, sample and chart builders
tests/       rule checks and VBA source checks
```

## Notes

All DCs, stores, items and numbers are made up.

## License

MIT

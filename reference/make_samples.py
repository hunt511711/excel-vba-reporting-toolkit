"""Write the sample input files and the template workbook the macros run on.

    python reference/make_samples.py
Six weekly CSV files go to samples/input/, with a few planted data problems so
the checks have something to find.
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.workbook.defined_name import DefinedName

ROOT = Path(__file__).resolve().parents[1]
SEED = 1212
FIRST_SUNDAY = pd.Timestamp("2025-09-07")
WEEKS = 6
DCS = {"DC01": 0.985, "DC02": 0.972, "DC03": 0.955}


def main() -> None:
    rng = np.random.default_rng(SEED)
    inp = ROOT / "samples" / "input"
    inp.mkdir(parents=True, exist_ok=True)
    for old in inp.glob("*.csv"):
        old.unlink()
    line_id = 700000
    for w in range(WEEKS):
        start = FIRST_SUNDAY + pd.Timedelta(weeks=w)
        rows = []
        for dc, fill in DCS.items():
            fill_w = fill - (0.025 if dc == "DC03" and w >= 3 else 0)
            for _ in range(rng.integers(140, 200)):
                line_id += 1
                ordered = int(rng.integers(1, 12) * 6)
                short = rng.random() > fill_w
                shipped = int(ordered * rng.uniform(0, 0.8)) if short else ordered
                rows.append({"OrderLineID": f"L{line_id}", "DC": dc, "Store": f"S{rng.integers(100, 160)}",
                             "Item": f"I{rng.integers(2000, 2400)}",
                             "ShipDate": (start + pd.Timedelta(days=int(rng.integers(1, 6)))).strftime("%Y-%m-%d"),
                             "QtyOrdered": ordered, "QtyShipped": shipped})
        df = pd.DataFrame(rows)
        if w == 1:
            df = pd.concat([df, df.iloc[[5]]], ignore_index=True)          # duplicate line
            df.loc[10, "DC"] = ""                                         # blank DC
        if w == 2:
            df.loc[3, "QtyOrdered"] = -12                                 # negative quantity
            df.loc[4, "QtyShipped"] = df.loc[4, "QtyOrdered"] + 6         # shipped more than ordered
        if w == 4:
            df["QtyShipped"] = df.QtyShipped.astype(object)
            df.loc[7, "QtyShipped"] = "n/a"                               # text in a number column
            df.loc[8, "ShipDate"] = "2024-09-15"                          # date from last year
        df.to_csv(inp / f"orders_week_{start:%Y%m%d}.csv", index=False)

    wb = Workbook()
    ws = wb.active
    ws.title = "Start"
    lines = ["Excel VBA reporting toolkit", "",
             "1. Alt+F11, File > Import File, and import every .bas file in the vba folder (modUtilities first).",
             "2. Save this workbook as .xlsm.",
             "3. Run RunWeeklyProcess (Alt+F8) and pick the samples/input folder.",
             "4. Run ExportByDC to save one file per DC and open Outlook drafts for review.",
             "", "Settings holds the reporting window. Contacts holds one email address per DC (example addresses)."]
    for i, t in enumerate(lines, 1):
        ws.cell(i, 1, t)
    ws["A1"].font = Font(bold=True, size=14)
    ws.column_dimensions["A"].width = 100
    s = wb.create_sheet("Settings")
    s["A1"], s["A3"], s["A4"] = "Last refresh", "Window start", "Window end"
    s["B3"] = FIRST_SUNDAY.to_pydatetime()
    s["B4"] = (FIRST_SUNDAY + pd.Timedelta(weeks=WEEKS) - pd.Timedelta(days=1)).to_pydatetime()
    for c in ("B3", "B4"):
        s[c].number_format = "yyyy-mm-dd"
    wb.defined_names["WindowStart"] = DefinedName("WindowStart", attr_text="Settings!$B$3")
    wb.defined_names["WindowEnd"] = DefinedName("WindowEnd", attr_text="Settings!$B$4")
    c = wb.create_sheet("Contacts")
    c.append(["DC", "Email"])
    for dc in DCS:
        c.append([dc, f"{dc.lower()}.manager@example.com"])
    wb.save(ROOT / "samples" / "ReportingToolkit_Template.xlsx")
    print(f"{WEEKS} files in samples/input, template workbook written")


if __name__ == "__main__":
    main()

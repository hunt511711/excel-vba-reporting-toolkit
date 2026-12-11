"""Python version of the macros' logic, used to produce the expected outputs and to test the rules.

The macros and this file follow the same rules:
  CombineFolder      every CSV in name order, first header kept, SourceFile column added
  RunDataChecks      blank or duplicate OrderLineID, blank DC, ShipDate not a date or outside the
                     window, quantities not numeric or negative, shipped more than ordered
  BuildWeeklyReport  unit fill rate = shipped / ordered by Saturday week ending and DC, plus network,
                     leaving out every row listed by the checks

    python reference/toolkit_reference.py     # writes samples/expected/
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
WINDOW = (pd.Timestamp("2025-09-07"), pd.Timestamp("2025-10-18"))


def combine(folder: Path) -> pd.DataFrame:
    frames = []
    for f in sorted(folder.glob("*.csv")):
        df = pd.read_csv(f, dtype=str, keep_default_na=False)
        df["SourceFile"] = f.name
        frames.append(df)
    return pd.concat(frames, ignore_index=True)


def _num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.replace("", None), errors="coerce")


def data_checks(df: pd.DataFrame, window=WINDOW) -> pd.DataFrame:
    issues = []
    seen: dict[str, int] = {}
    ordered, shipped = _num(df.QtyOrdered), _num(df.QtyShipped)
    dates = pd.to_datetime(df.ShipDate, errors="coerce")
    for i, r in df.iterrows():
        row = i + 2                                   # sheet row: header is row 1
        key = r.OrderLineID.strip()
        if not key:
            issues.append((row, "OrderLineID", "Blank OrderLineID", ""))
        elif key in seen:
            issues.append((row, "OrderLineID", f"Duplicate OrderLineID (first on row {seen[key]})", key))
        else:
            seen[key] = row
        if not r.DC.strip():
            issues.append((row, "DC", "Blank DC", ""))
        if pd.isna(dates[i]):
            issues.append((row, "ShipDate", "ShipDate is not a date", r.ShipDate))
        elif not window[0] <= dates[i] <= window[1]:
            issues.append((row, "ShipDate", "ShipDate outside the reporting window", r.ShipDate))
        if pd.isna(ordered[i]):
            issues.append((row, "QtyOrdered", "QtyOrdered is not a number", r.QtyOrdered))
        elif ordered[i] < 0:
            issues.append((row, "QtyOrdered", "Negative QtyOrdered", r.QtyOrdered))
        if pd.isna(shipped[i]):
            issues.append((row, "QtyShipped", "QtyShipped is not a number", r.QtyShipped))
        elif not pd.isna(ordered[i]) and shipped[i] > ordered[i]:
            issues.append((row, "QtyShipped", "Shipped more than ordered", r.QtyShipped))
    return pd.DataFrame(issues, columns=["Row", "Column", "Problem", "Value"])


def week_ending(d: pd.Series) -> pd.Series:
    """Saturday ending the Sunday-to-Saturday week (VBA: d + 7 - Weekday(d, vbSunday))."""
    weekday_sun1 = (d.dt.dayofweek + 1) % 7 + 1
    return d + pd.to_timedelta(7 - weekday_sun1, unit="D")


def weekly_report(df: pd.DataFrame, issues: pd.DataFrame | None = None) -> pd.DataFrame:
    if issues is not None and len(issues):
        df = df.drop(index=issues.Row.unique() - 2)
    d = pd.DataFrame({"date": pd.to_datetime(df.ShipDate, errors="coerce"), "dc": df.DC,
                      "o": _num(df.QtyOrdered), "s": _num(df.QtyShipped)}).dropna(subset=["date", "o", "s"])
    d["week"] = week_ending(d.date)
    g = d.groupby(["week", "dc"])[["o", "s"]].sum()
    rate = (g.s / g.o.where(g.o > 0)).unstack("dc")
    rate = rate[[c for c in sorted(rate.columns)]]
    net = d.groupby("week")[["o", "s"]].sum()
    rate["Network"] = net.s / net.o
    rate.index.name = "Week ending"
    return rate.reset_index()


def main() -> None:
    out = ROOT / "samples" / "expected"
    out.mkdir(parents=True, exist_ok=True)
    df = combine(ROOT / "samples" / "input")
    issues = data_checks(df)
    rpt = weekly_report(df, issues)
    df.to_csv(out / "combined_data.csv", index=False)
    issues.to_csv(out / "issues.csv", index=False)
    rpt.round({c: 4 for c in rpt.columns[1:]}).to_csv(out / "weekly_report.csv", index=False, date_format="%Y-%m-%d")
    print(f"{len(df)} rows combined, {len(issues)} issues")
    print(issues.to_string(index=False))
    print(rpt.round({c: 3 for c in rpt.columns[1:]}).to_string(index=False))


if __name__ == "__main__":
    main()

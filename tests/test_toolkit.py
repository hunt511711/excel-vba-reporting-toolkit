import re
import sys
from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "reference"))
from toolkit_reference import combine, data_checks, week_ending, weekly_report  # noqa: E402

VBA = {p.stem: p.read_text() for p in (ROOT / "vba").glob("*.bas")}
ALL_VBA = "\n".join(VBA.values())


@pytest.fixture(scope="module")
def data():
    return combine(ROOT / "samples" / "input")


# ---- the rules (Python reference) ----------------------------------------------------------

def test_combine_keeps_every_row_and_tags_the_source(data):
    expected = sum(len(pd.read_csv(f)) for f in (ROOT / "samples" / "input").glob("*.csv"))
    assert len(data) == expected
    assert data.SourceFile.nunique() == 6


def test_checks_find_exactly_the_planted_problems(data):
    problems = sorted(data_checks(data).Problem.str.replace(r" \(first on row \d+\)", "", regex=True))
    assert problems == sorted(["Blank DC", "Duplicate OrderLineID", "Negative QtyOrdered", "Shipped more than ordered",
                               "Shipped more than ordered", "QtyShipped is not a number",
                               "ShipDate outside the reporting window"])


def test_week_ending_is_the_saturday_like_vba():
    days = pd.Series(pd.date_range("2025-09-07", "2025-09-13"))     # Sunday to Saturday
    assert (week_ending(days) == pd.Timestamp("2025-09-13")).all()
    assert week_ending(pd.Series([pd.Timestamp("2025-09-14")]))[0] == pd.Timestamp("2025-09-20")


def test_report_leaves_out_flagged_rows(data):
    rpt = weekly_report(data, data_checks(data))
    vals = rpt.drop(columns="Week ending")
    assert ((vals > 0) & (vals <= 1)).all().all()
    assert len(rpt) == 6 and list(rpt.columns[1:]) == ["DC01", "DC02", "DC03", "Network"]


def test_expected_outputs_are_current(data):
    saved = pd.read_csv(ROOT / "samples" / "expected" / "weekly_report.csv")
    fresh = weekly_report(data, data_checks(data))
    assert saved.drop(columns="Week ending").values == pytest.approx(fresh.drop(columns="Week ending").values, abs=1e-4)


# ---- the VBA source --------------------------------------------------------------------------

def test_every_module_is_named_and_explicit():
    for stem, text in VBA.items():
        assert text.startswith(f'Attribute VB_Name = "{stem}"')
        assert "Option Explicit" in text


def test_blocks_are_balanced():
    for stem, text in VBA.items():
        code = "\n".join(l.split("'")[0] for l in text.splitlines())
        subs = len(re.findall(r"^\s*(Public |Private )?Sub \w+", code, re.M))
        funcs = len(re.findall(r"^\s*(Public |Private )?Function \w+", code, re.M))
        assert subs == len(re.findall(r"^\s*End Sub", code, re.M)), stem
        assert funcs == len(re.findall(r"^\s*End Function", code, re.M)), stem
        assert len(re.findall(r"^\s*With\b", code, re.M)) == len(re.findall(r"^\s*End With", code, re.M)), stem


def test_every_called_helper_exists():
    defined = set(re.findall(r"(?:Sub|Function) (\w+)\(", ALL_VBA))
    for name in ["FastModeOn", "FastModeOff", "LastRow", "GetSheet", "WriteLog", "PickFolder", "HeaderCol",
                 "CombineFolderPath", "RunDataChecks", "BuildWeeklyReport", "WeekEnding"]:
        assert name in defined, name


def test_macros_never_send_mail():
    code = "\n".join(l.split("'")[0] for l in ALL_VBA.splitlines())
    assert ".Send" not in code
    assert ".Display" in code


def test_every_error_path_restores_excel():
    for stem, text in VBA.items():
        for block in re.findall(r"^Fail:\n(.*?)End Sub", text, re.M | re.S):
            assert "FastModeOff" in block, stem

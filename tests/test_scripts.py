import subprocess
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import dedupe_rows  # noqa: E402
import highlight_anomalies  # noqa: E402
import merge_workbooks  # noqa: E402
import pivot_summary  # noqa: E402
import validate_columns  # noqa: E402

SCRIPTS = ["merge_workbooks", "dedupe_rows", "validate_columns", "pivot_summary", "highlight_anomalies"]


@pytest.fixture
def book(tmp_path):
    df = pd.DataFrame({
        "id": [1, 2, 2, 3, 4, 5, 6, 7],
        "cat": ["a", "b", "b", "a", None, "b", "a", "b"],
        "n": [10, 11, 11, 12, 10, 11, 12, 500],
    })
    p = tmp_path / "in.xlsx"
    df.to_excel(p, index=False)
    return p


@pytest.mark.parametrize("name", SCRIPTS)
def test_help_works(name):
    r = subprocess.run([sys.executable, str(ROOT / "scripts" / f"{name}.py"), "--help"], capture_output=True, text=True)
    assert r.returncode == 0 and "usage" in r.stdout.lower()


def test_merge_adds_source_file(book, tmp_path):
    out = tmp_path / "m.xlsx"
    assert merge_workbooks.main([str(book), str(book), "-o", str(out)]) == 0
    df = pd.read_excel(out)
    assert len(df) == 16 and set(df["source_file"]) == {"in.xlsx"}


def test_dedupe_all_columns_and_keys(book, tmp_path):
    out = tmp_path / "d.xlsx"
    assert dedupe_rows.main([str(book), "-o", str(out)]) == 0
    assert len(pd.read_excel(out)) == 7
    assert dedupe_rows.main([str(book), "-o", str(out), "--keys", "cat"]) == 0
    assert len(pd.read_excel(out)) == 3  # a, b, blank
    assert dedupe_rows.main([str(book), "-o", str(out), "--keys", "nope"]) == 2


def test_validate_reports_missing_and_blank(book):
    assert validate_columns.main([str(book), "--required", "id", "n"]) == 0
    assert validate_columns.main([str(book), "--required", "cat"]) == 1  # blank at Excel row 6
    assert validate_columns.main([str(book), "--required", "zzz"]) == 1
    df = pd.read_excel(book)
    assert validate_columns.validate(df, ["cat"]) == ["blank in 'cat' at Excel row(s): 6"]


def test_pivot_values(book, tmp_path):
    out = tmp_path / "p.xlsx"
    assert pivot_summary.main([str(book), "-o", str(out), "--index", "cat", "--values", "n"]) == 0
    t = pd.read_excel(out, index_col=0)
    assert t.loc["a", "n"] == 34 and t.loc["All", "n"] == 10 + 11 + 11 + 12 + 11 + 12 + 500


def test_highlight_marks_only_outlier(book, tmp_path):
    out = tmp_path / "h.xlsx"
    assert highlight_anomalies.main([str(book), "-o", str(out), "--column", "n"]) == 0
    ws = load_workbook(out).active
    filled = [c.row for row in ws.iter_rows() for c in row if c.fill.fgColor.rgb == "00FFFF00"]
    assert filled == [9]  # the 500, Excel row 9
    assert highlight_anomalies.main([str(book), "-o", str(out), "--column", "nope"]) == 2


def test_highlight_uses_first_sheet_even_if_other_is_active(book, tmp_path):
    wb = load_workbook(book)
    wb.create_sheet("Other")
    wb.active = 1  # make the second sheet the active one
    src = tmp_path / "two_sheets.xlsx"
    wb.save(src)
    out = tmp_path / "h2.xlsx"
    assert highlight_anomalies.main([str(src), "-o", str(out), "--column", "n"]) == 0
    wb2 = load_workbook(out)
    filled = [c.row for row in wb2.worksheets[0].iter_rows() for c in row if c.fill.fgColor.rgb == "00FFFF00"]
    assert filled == [9]


def test_output_equal_to_input_is_refused(book, capsys):
    p = str(book)
    assert merge_workbooks.main([p, "-o", p]) == 2
    assert dedupe_rows.main([p, "-o", p]) == 2
    assert highlight_anomalies.main([p, "-o", p, "--column", "n"]) == 2
    assert "same as an input" in capsys.readouterr().err
    assert len(pd.read_excel(book)) == 8  # input untouched


def test_validate_treats_whitespace_as_blank(tmp_path):
    p = tmp_path / "ws.xlsx"
    pd.DataFrame({"a": ["x", "   ", "y"]}).to_excel(p, index=False)
    assert validate_columns.main([str(p), "--required", "a"]) == 1


def test_pivot_mean_on_text_column_exits_cleanly(book, tmp_path, capsys):
    out = tmp_path / "p2.xlsx"
    assert pivot_summary.main([str(book), "-o", str(out), "--index", "n", "--values", "cat", "--agg", "mean"]) == 2
    assert "is it numeric" in capsys.readouterr().err


@pytest.mark.parametrize("argv", [
    lambda m, p: merge_workbooks.main([str(p / "nope.xlsx"), "-o", str(p / "o.xlsx")]),
    lambda m, p: dedupe_rows.main([str(p / "nope.xlsx"), "-o", str(p / "o.xlsx")]),
    lambda m, p: validate_columns.main([str(p / "nope.xlsx"), "--required", "a"]),
    lambda m, p: pivot_summary.main([str(p / "nope.xlsx"), "-o", str(p / "o.xlsx"), "--index", "a", "--values", "b"]),
    lambda m, p: highlight_anomalies.main([str(p / "nope.xlsx"), "-o", str(p / "o.xlsx"), "--column", "a"]),
])
def test_missing_input_file_exits_2_with_message(argv, tmp_path, capsys):
    with pytest.raises(SystemExit) as e:
        argv(None, tmp_path)
    assert e.value.code == 2 and "file not found" in capsys.readouterr().err


def test_highlight_refuses_text_column(book, tmp_path, capsys):
    assert highlight_anomalies.main([str(book), "-o", str(tmp_path / "t.xlsx"), "--column", "cat"]) == 2
    assert "no numeric values" in capsys.readouterr().err


@pytest.mark.parametrize("name", ["merge_workbooks", "dedupe_rows", "validate_columns", "pivot_summary", "highlight_anomalies"])
def test_non_excel_input_exits_2(name, tmp_path):
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook")
    extra = {"merge_workbooks": [], "dedupe_rows": [], "validate_columns": ["--required", "a"],
             "pivot_summary": ["--index", "a", "--values", "b"], "highlight_anomalies": ["--column", "a"]}[name]
    out = ["-o", str(tmp_path / "o.xlsx")] if name != "validate_columns" else []
    r = subprocess.run([sys.executable, str(ROOT / "scripts" / f"{name}.py"), str(bad), *out, *extra], capture_output=True, text=True)
    assert r.returncode == 2 and "Traceback" not in r.stderr and "cannot read" in r.stderr


def test_merge_refuses_existing_source_file_column(tmp_path, capsys):
    a = tmp_path / "a.xlsx"
    pd.DataFrame({"x": [1], "source_file": ["old"]}).to_excel(a, index=False)
    out = tmp_path / "o.xlsx"
    assert merge_workbooks.main([str(a), "-o", str(out)]) == 2
    assert "source_file" in capsys.readouterr().err and not out.exists()


def test_pivot_refuses_output_equal_to_input(book, capsys):
    p = str(book)
    assert pivot_summary.main([p, "-o", p, "--index", "cat", "--values", "n"]) == 2
    assert "same as an input" in capsys.readouterr().err
    assert len(pd.read_excel(book)) == 8


def test_missing_output_folder_exits_2_without_traceback(book, tmp_path, capsys):
    p, out = str(book), str(tmp_path / "no_such_dir" / "o.xlsx")
    assert merge_workbooks.main([p, "-o", out]) == 2
    assert dedupe_rows.main([p, "-o", out]) == 2
    assert pivot_summary.main([p, "-o", out, "--index", "cat", "--values", "n"]) == 2
    assert highlight_anomalies.main([p, "-o", out, "--column", "n"]) == 2
    err = capsys.readouterr().err
    assert err.count("output folder does not exist") == 4
    assert not (tmp_path / "no_such_dir").exists()


def _sheet(path, rows):
    from openpyxl import Workbook
    wb = Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(path)


def test_highlight_row_numbers_with_a_blank_row_inside_the_data(tmp_path):
    vals = [10, 11, 12, 10, 11, 12, 10, 11, 999, 12]
    rows = [["item", "amount"]] + [[f"x{k}", v] for k, v in enumerate(vals)]
    rows.insert(4, [])  # blank Excel row 5
    src, out = tmp_path / "gap.xlsx", tmp_path / "o.xlsx"
    _sheet(src, rows)
    assert highlight_anomalies.main([str(src), "-o", str(out), "--column", "amount"]) == 0
    ws = load_workbook(out).active
    filled = [c.coordinate for row in ws.iter_rows() for c in row if c.fill.fgColor.rgb == "00FFFF00"]
    assert filled == ["B11"] and ws["B11"].value == 999  # pandas keeps the blank row, so +2 still lines up


def test_highlight_with_title_rows_above_header_fails_cleanly(tmp_path, capsys):
    src = tmp_path / "title.xlsx"
    _sheet(src, [["Sales report"], [], ["item", "amount"], ["a", 1], ["b", 2]])
    assert highlight_anomalies.main([str(src), "-o", str(tmp_path / "o.xlsx"), "--column", "amount"]) == 2
    assert "unknown column" in capsys.readouterr().err

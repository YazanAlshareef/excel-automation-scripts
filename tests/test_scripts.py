import subprocess
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import _common  # noqa: E402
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
    ws = load_workbook(out).worksheets[0]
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
    ws = wb.worksheets[0]
    for r in rows:
        ws.append(r)
    wb.save(path)


def test_highlight_row_numbers_with_a_blank_row_inside_the_data(tmp_path):
    vals = [10, 11, 12, 10, 11, 12, 10, 11, 999, 12]
    rows = [["item", "amount"]] + [[f"x{k}", v] for k, v in enumerate(vals)]
    rows.insert(4, [])  # blank Excel row 5
    src, out = tmp_path / "gap.xlsx", tmp_path / "o.xlsx"
    _sheet(src, rows)
    assert highlight_anomalies.main([str(src), "-o", str(out), "--column", "amount"]) == 0
    ws = load_workbook(out).worksheets[0]
    filled = [c.coordinate for row in ws.iter_rows() for c in row if c.fill.fgColor.rgb == "00FFFF00"]
    assert filled == ["B11"] and ws["B11"].value == 999  # pandas keeps the blank row, so +2 still lines up


def test_highlight_with_title_rows_above_header_fails_cleanly(tmp_path, capsys):
    src = tmp_path / "title.xlsx"
    _sheet(src, [["Sales report"], [], ["item", "amount"], ["a", 1], ["b", 2]])
    assert highlight_anomalies.main([str(src), "-o", str(tmp_path / "o.xlsx"), "--column", "amount"]) == 2
    assert "unknown column" in capsys.readouterr().err


def test_pivot_columns_spreads_values_with_totals(tmp_path):
    p = tmp_path / "r.xlsx"
    pd.DataFrame({
        "cat": ["a", "a", "b", "b", "b"],
        "reg": ["x", "y", "x", "y", "y"],
        "n": [1, 2, 3, 4, 5],
    }).to_excel(p, index=False)
    out = tmp_path / "p.xlsx"
    assert pivot_summary.main([str(p), "-o", str(out), "--index", "cat", "--values", "n", "--columns", "reg"]) == 0
    got = pd.read_excel(out).set_index("cat")
    assert list(got.loc["a"]) == [1, 2, 3]
    assert list(got.loc["b"]) == [3, 9, 12]
    assert list(got.loc["All"]) == [4, 11, 15]


@pytest.mark.parametrize("agg,expected", [
    ("count", {"a": 3, "b": 4, "All": 7}),
    ("min", {"a": 10, "b": 11, "All": 10}),
    ("max", {"a": 12, "b": 500, "All": 500}),
    ("mean", {"a": 11.33, "b": 133.25, "All": 81.0}),
])
def test_pivot_other_aggregations(book, tmp_path, agg, expected):
    out = tmp_path / f"{agg}.xlsx"
    assert pivot_summary.main([str(book), "-o", str(out), "--index", "cat", "--values", "n", "--agg", agg]) == 0
    got = pd.read_excel(out)
    assert dict(zip(got["cat"], got["n"])) == expected  # blank cat row is left out, see README


def _filled_rows(path, col=1):
    ws = load_workbook(path).worksheets[0]
    cells = next(ws.iter_cols(min_col=col, max_col=col))
    return [c.row for c in cells if c.fill.fgColor.rgb == "00FFFF00"]


def test_highlight_k_changes_how_far_out_a_value_must_be(book, tmp_path):
    out = tmp_path / "h.xlsx"
    assert highlight_anomalies.main([str(book), "-o", str(out), "--column", "n", "--k", "0"]) == 0
    assert _filled_rows(out, col=3) == [2, 6, 9]  # 10, 10 (below Q1) and 500
    assert highlight_anomalies.main([str(book), "-o", str(out), "--column", "n", "--k", "100"]) == 0
    assert _filled_rows(out, col=3) == [9]


def test_highlight_skips_empty_cells_and_keeps_row_numbers(tmp_path):
    p = tmp_path / "g.xlsx"
    pd.DataFrame({"n": [10, None, 11, 12, None, 10, 11, 500]}).to_excel(p, index=False)
    out = tmp_path / "gh.xlsx"
    assert highlight_anomalies.main([str(p), "-o", str(out), "--column", "n"]) == 0
    assert _filled_rows(out) == [9]


def test_header_only_workbook(tmp_path, capsys):
    p = tmp_path / "e.xlsx"
    pd.DataFrame({"a": [], "b": []}).to_excel(p, index=False)
    assert dedupe_rows.main([str(p), "-o", str(tmp_path / "d.xlsx")]) == 0
    assert "0 rows in" in capsys.readouterr().out
    assert validate_columns.main([str(p), "--required", "a"]) == 0
    assert merge_workbooks.main([str(p), str(p), "-o", str(tmp_path / "m.xlsx")]) == 0
    assert highlight_anomalies.main([str(p), "-o", str(tmp_path / "h.xlsx"), "--column", "a"]) == 2
    assert "no numeric values" in capsys.readouterr().err


def test_merge_reads_only_the_first_sheet(book, tmp_path):
    multi = tmp_path / "multi.xlsx"
    with pd.ExcelWriter(multi) as w:
        pd.DataFrame({"id": [1, 2]}).to_excel(w, sheet_name="first", index=False)
        pd.DataFrame({"id": [9, 9, 9]}).to_excel(w, sheet_name="second", index=False)
    out = tmp_path / "m.xlsx"
    assert merge_workbooks.main([str(multi), str(book), "-o", str(out)]) == 0
    counts = pd.read_excel(out)["source_file"].value_counts().to_dict()
    assert counts == {"in.xlsx": 8, "multi.xlsx": 2}


def test_common_fail_and_missing_columns(capsys):
    assert _common.fail("bad thing") == 2
    assert capsys.readouterr().err == "error: bad thing\n"
    df = pd.DataFrame({"a": [1], "b": [2]})
    assert _common.missing_columns(df, ["z", "a", "y"]) == ["z", "y"]
    assert _common.missing_columns(df, []) == []


# --- untrusted input -------------------------------------------------------------------------


def hostile_book(path):
    """A workbook whose text cells start with "=" and "@" (stored as strings, not formulas)."""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.worksheets[0]
    ws.append(["name", "n"])
    ws.append(['=HYPERLINK("http://example.invalid","x")', 1])
    ws.append(["=1+1", 2])
    ws.append(["safe", 3])
    for row in ws.iter_rows(min_row=2, max_col=1):
        row[0].data_type = "s"
    wb.save(path)


def formula_cells(path):
    ws = load_workbook(path).worksheets[0]
    return [c.coordinate for row in ws.iter_rows() for c in row if c.data_type == "f"]


def test_hostile_input_really_is_text(tmp_path):
    p = tmp_path / "h.xlsx"
    hostile_book(p)
    assert formula_cells(p) == []
    assert pd.read_excel(p)["name"].tolist()[1] == "=1+1"


def test_dedupe_keeps_formula_text_as_text(tmp_path):
    src, out = tmp_path / "h.xlsx", tmp_path / "o.xlsx"
    hostile_book(src)
    assert dedupe_rows.main([str(src), "-o", str(out)]) == 0
    assert formula_cells(out) == []
    assert pd.read_excel(out)["name"].tolist() == ['=HYPERLINK("http://example.invalid","x")', "=1+1", "safe"]


def test_merge_keeps_formula_text_as_text(tmp_path):
    src, out = tmp_path / "h.xlsx", tmp_path / "o.xlsx"
    hostile_book(src)
    assert merge_workbooks.main([str(src), "-o", str(out)]) == 0
    assert formula_cells(out) == []
    assert pd.read_excel(out)["name"].tolist()[1] == "=1+1"


def test_pivot_keeps_formula_text_as_text(tmp_path):
    src, out = tmp_path / "h.xlsx", tmp_path / "o.xlsx"
    hostile_book(src)
    assert pivot_summary.main([str(src), "-o", str(out), "--index", "name", "--values", "n"]) == 0
    assert formula_cells(out) == []


def test_archive_too_large_is_refused(tmp_path, monkeypatch, capsys):
    p = tmp_path / "big.xlsx"
    pd.DataFrame({"a": range(500)}).to_excel(p, index=False)
    monkeypatch.setattr(_common, "MAX_UNPACKED_BYTES", 1000)
    with pytest.raises(SystemExit) as e:
        dedupe_rows.main([str(p), "-o", str(tmp_path / "o.xlsx")])
    assert e.value.code == 2
    assert "expand" in capsys.readouterr().err


def test_zip_with_too_many_entries_is_refused(tmp_path, monkeypatch):
    p = tmp_path / "many.xlsx"
    pd.DataFrame({"a": [1]}).to_excel(p, index=False)
    monkeypatch.setattr(_common, "MAX_ENTRIES", 2)
    assert "too many entries" in _common.archive_problem(p)


def test_file_over_size_limit_is_refused(tmp_path, monkeypatch):
    p = tmp_path / "x.xlsx"
    pd.DataFrame({"a": [1]}).to_excel(p, index=False)
    monkeypatch.setattr(_common, "MAX_FILE_BYTES", 10)
    assert "larger than" in _common.archive_problem(p)


def test_real_compressed_bomb_is_refused(tmp_path):
    """600 MB of zeros compresses to well under 1 MB; the check reads only the zip index."""
    import zipfile

    p = tmp_path / "bomb.xlsx"
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        with z.open("xl/big.bin", "w", force_zip64=True) as f:
            chunk = bytes(1 << 20)
            for _ in range(600):
                f.write(chunk)
    assert p.stat().st_size < 5 * 2**20
    assert "expand" in _common.archive_problem(p)


def test_non_zip_file_is_refused(tmp_path):
    p = tmp_path / "fake.xlsx"
    p.write_text("not a workbook")
    assert _common.archive_problem(p) == "not a valid .xlsx (zip) file"

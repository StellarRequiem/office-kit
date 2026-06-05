"""Generate workbooks, then re-open them to confirm: typed (not stringified)
values, display formats, styled/frozen header, live total-row formulas, charts
persisted to the file, and the reader round-trip."""
import zipfile

import openpyxl

from office_kit.xlsx import (Workbook, bar_chart, fmt, kpi_cards, read_table,
                             title_block, write_table)


def test_write_and_read_roundtrip(tmp_path):
    wb = Workbook()
    ws = wb.sheet("S")
    write_table(ws, ["Name", "Score"], [["a", 1.5], ["b", 2.5]],
                number_formats={"Score": fmt.NUMBER2})
    p = wb.save(tmp_path / "r.xlsx")
    assert read_table(p, "S") == [{"Name": "a", "Score": 1.5}, {"Name": "b", "Score": 2.5}]


def test_values_are_numeric_not_strings(tmp_path):
    wb = Workbook(); ws = wb.sheet("S")
    write_table(ws, ["Pct"], [[0.25]], number_formats={"Pct": fmt.PERCENT})
    p = wb.save(tmp_path / "n.xlsx")
    cell = openpyxl.load_workbook(p)["S"].cell(row=2, column=1)
    assert isinstance(cell.value, float) and cell.value == 0.25   # stored numeric
    assert cell.number_format == fmt.PERCENT                      # display only


def test_header_styled_and_frozen(tmp_path):
    wb = Workbook(); ws = wb.sheet("S")
    write_table(ws, ["H1", "H2"], [[1, 2]])
    chk = openpyxl.load_workbook(wb.save(tmp_path / "h.xlsx"))["S"]
    h = chk.cell(row=1, column=1)
    assert h.value == "H1" and h.font.bold is True
    assert chk.freeze_panes == "A2"


def test_total_row_is_a_live_formula(tmp_path):
    wb = Workbook(); ws = wb.sheet("S")
    write_table(ws, ["X", "N"], [["a", 10], ["b", 20]],
                total_row={"X": "Total", "N": "sum"})
    chk = openpyxl.load_workbook(wb.save(tmp_path / "t.xlsx"))["S"]
    assert chk.cell(row=4, column=1).value == "Total"
    assert chk.cell(row=4, column=2).value == "=SUM(B2:B3)"


def test_multi_sheet_and_chart_persisted(tmp_path):
    wb = Workbook()
    a = wb.sheet("A"); b = wb.sheet("B")
    write_table(a, ["k", "v"], [["x", 1], ["y", 2]])
    write_table(b, ["k", "v"], [["p", 3], ["q", 4]])
    bar_chart(b, anchor="E2", title="C", data_ref="B1:B3", cats_ref="A2:A3")
    p = wb.save(tmp_path / "m.xlsx")
    assert openpyxl.load_workbook(p).sheetnames == ["A", "B"]
    with zipfile.ZipFile(p) as z:                      # chart written to the file
        assert any("chart" in n for n in z.namelist())


def test_title_block_and_kpis(tmp_path):
    wb = Workbook(); ws = wb.sheet("S")
    nxt = title_block(ws, "Report", "subtitle")
    kpi_cards(ws, [("Brier", 0.26, "lower=better")], row=nxt)
    chk = openpyxl.load_workbook(wb.save(tmp_path / "k.xlsx"))["S"]
    assert chk.cell(row=1, column=1).value == "Report"


def test_read_table_ignores_wider_sheet(tmp_path):
    # a merged title banner makes the sheet wider than the table; the reader
    # must not invent phantom columns for it.
    wb = Workbook(); ws = wb.sheet("S")
    r = title_block(ws, "T", "s")                      # merges 6 columns
    write_table(ws, ["A", "B"], [["x", 1]], start_row=r)
    rows = read_table(wb.save(tmp_path / "w.xlsx"), "S", header_row=r)
    assert rows == [{"A": "x", "B": 1}]

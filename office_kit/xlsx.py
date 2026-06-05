"""office_kit.xlsx — produce professional Excel workbooks programmatically.

Thin, opinionated helpers over openpyxl so a polished, correctly-typed workbook is
a few calls instead of a hundred lines of styling boilerplate:

  * ``write_table``  — a banded, bordered, typed table with a styled header,
    frozen header row, autofilter, and an optional total row;
  * ``kpi_cards``    — a row of labeled metric "cards" for a summary sheet;
  * ``bar_chart`` / ``line_chart`` — native Excel charts over a data range;
  * ``Workbook``     — a small builder that ties sheets together and saves;
  * ``read_table``   — pull a sheet back into list-of-dicts, so a generated file
    can be re-opened and independently verified (no trust required).

Numbers are written as real numbers/dates with display *number formats*, never as
pre-formatted strings — so the file stays sortable, filterable, and chartable in
Excel. That is the difference between a spreadsheet and a screenshot of one.
"""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable, Sequence

from openpyxl import Workbook as _OpenpyxlWorkbook
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# --- palette (professional, accessible-contrast) --------------------------
NAVY = "1F4E78"        # header fill
ACCENT = "2E75B6"      # section / accent
BAND = "F2F6FB"        # alternating row band
GRID = "BFBFBF"        # cell borders
GOOD = "548235"        # green
BAD = "C00000"         # red
INK = "1A1A1A"         # near-black body text
MUTED = "595959"       # secondary text
FONT = "Calibri"


# --- number formats (display only — the stored value stays numeric) -------
class fmt:
    CURRENCY = "$#,##0.00"
    CURRENCY0 = "$#,##0"
    PERCENT = "0.0%"
    PERCENT2 = "0.00%"
    NUMBER = "#,##0"
    NUMBER2 = "#,##0.00"
    NUMBER4 = "#,##0.0000"
    DATE = "yyyy-mm-dd"
    DATETIME = "yyyy-mm-dd hh:mm"


def _font(color: str = INK, *, bold: bool = False, size: int = 11) -> Font:
    return Font(name=FONT, color=color, bold=bold, size=size)


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _thin_border(color: str = GRID) -> Border:
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def write_table(
    ws: Worksheet,
    headers: Sequence[str],
    rows: Iterable[Sequence[Any]],
    *,
    start_row: int = 1,
    start_col: int = 1,
    number_formats: dict[str, str] | None = None,
    col_widths: dict[str, float] | None = None,
    banded: bool = True,
    freeze_header: bool = True,
    autofilter: bool = True,
    total_row: dict[str, str] | None = None,
) -> tuple[int, int]:
    """Write a professional table and return ``(last_row, last_col)`` (1-based).

    ``number_formats`` / ``col_widths`` are keyed by header label. ``total_row``
    maps a header label to an aggregate: ``"sum"``, ``"avg"``, ``"count"`` or a
    literal string (e.g. ``"Total"``) — written below the data with SUBTOTAL-style
    Excel formulas so it recomputes live.
    """
    rows = [list(r) for r in rows]
    number_formats = number_formats or {}
    col_widths = col_widths or {}
    ncols = len(headers)
    hdr_border = _thin_border()

    # header
    for j, label in enumerate(headers):
        c = ws.cell(row=start_row, column=start_col + j, value=label)
        c.font = _font("FFFFFF", bold=True)
        c.fill = _fill(NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border

    # body
    for i, row in enumerate(rows):
        excel_row = start_row + 1 + i
        band = banded and (i % 2 == 1)
        for j in range(ncols):
            value = row[j] if j < len(row) else None
            c = ws.cell(row=excel_row, column=start_col + j, value=value)
            c.font = _font()
            c.border = _thin_border()
            if band:
                c.fill = _fill(BAND)
            label = headers[j]
            if label in number_formats:
                c.number_format = number_formats[label]
            c.alignment = Alignment(
                horizontal="right" if isinstance(value, (int, float)) and not isinstance(value, bool)
                else "left",
                vertical="center",
            )

    last_row = start_row + len(rows)

    # total row
    if total_row:
        last_row += 1
        for j, label in enumerate(headers):
            col = start_col + j
            c = ws.cell(row=last_row, column=col)
            c.font = _font(bold=True)
            c.fill = _fill("E2EAF4")
            c.border = _thin_border()
            spec = total_row.get(label)
            if spec in ("sum", "avg", "count"):
                col_letter = get_column_letter(col)
                rng = f"{col_letter}{start_row + 1}:{col_letter}{start_row + len(rows)}"
                func = {"sum": "SUM", "avg": "AVERAGE", "count": "COUNT"}[spec]
                c.value = f"={func}({rng})"
                if label in number_formats:
                    c.number_format = number_formats[label]
            elif spec is not None:
                c.value = spec

    last_col = start_col + ncols - 1

    # widths: explicit, else fit to content (capped)
    for j, label in enumerate(headers):
        letter = get_column_letter(start_col + j)
        if label in col_widths:
            ws.column_dimensions[letter].width = col_widths[label]
        else:
            longest = max(
                [len(str(label))] + [len(_disp(r[j])) for r in rows if j < len(r)],
                default=10,
            )
            ws.column_dimensions[letter].width = min(max(longest + 4, 10), 60)

    if freeze_header:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=start_col)
    if autofilter:
        ws.auto_filter.ref = (
            f"{get_column_letter(start_col)}{start_row}:"
            f"{get_column_letter(last_col)}{start_row + len(rows)}"
        )
    return last_row, last_col


def _disp(v: Any) -> str:
    if isinstance(v, float):
        return f"{v:,.2f}"
    if isinstance(v, (date, datetime)):
        return v.isoformat()
    return str(v) if v is not None else ""


def title_block(ws: Worksheet, title: str, subtitle: str = "", *, row: int = 1, span: int = 6) -> int:
    """Write a title + subtitle banner; return the next free row."""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    t = ws.cell(row=row, column=1, value=title)
    t.font = _font(NAVY, bold=True, size=18)
    t.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 26
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=span)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = _font(MUTED, size=11)
        return row + 3
    return row + 2


def kpi_cards(ws: Worksheet, kpis: Sequence[tuple[str, Any, str]], *, row: int = 1, start_col: int = 1) -> int:
    """Render KPI cards: a list of ``(label, value, note)``. Returns the next row.

    Each card spans 2 columns: a big value with a label above and a note below.
    """
    for k, (label, value, note) in enumerate(kpis):
        col = start_col + k * 2
        lab = ws.cell(row=row, column=col, value=label.upper())
        lab.font = _font(MUTED, bold=True, size=9)
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        val = ws.cell(row=row + 1, column=col, value=value)
        val.font = _font(NAVY, bold=True, size=20)
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)
        ws.row_dimensions[row + 1].height = 28
        n = ws.cell(row=row + 2, column=col, value=note)
        n.font = _font(MUTED, size=9)
        ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + 1)
        ws.column_dimensions[get_column_letter(col)].width = 16
        ws.column_dimensions[get_column_letter(col + 1)].width = 16
    return row + 4


def bar_chart(ws: Worksheet, *, anchor: str, title: str, data_ref: str,
              cats_ref: str, height: float = 8, width: float = 16) -> None:
    """Add a native bar chart. ``data_ref``/``cats_ref`` are A1 ranges incl. header."""
    chart = BarChart()
    chart.type = "col"
    chart.title = title
    chart.height = height
    chart.width = width
    chart.add_data(_ref(ws, data_ref), titles_from_data=True)
    chart.set_categories(_ref(ws, cats_ref))
    ws.add_chart(chart, anchor)


def line_chart(ws: Worksheet, *, anchor: str, title: str, data_ref: str,
               cats_ref: str, height: float = 8, width: float = 16) -> None:
    chart = LineChart()
    chart.title = title
    chart.height = height
    chart.width = width
    chart.add_data(_ref(ws, data_ref), titles_from_data=True)
    chart.set_categories(_ref(ws, cats_ref))
    ws.add_chart(chart, anchor)


def _ref(ws: Worksheet, a1: str) -> Reference:
    (c1, r1), (c2, r2) = _parse_a1(a1)
    return Reference(ws, min_col=c1, min_row=r1, max_col=c2, max_row=r2)


def _parse_a1(a1: str) -> tuple[tuple[int, int], tuple[int, int]]:
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(a1)
    return (c1, r1), (c2, r2)


class Workbook:
    """A small builder: ``Workbook().sheet("X")`` returns a worksheet you style
    with the helpers above; ``.save(path)`` writes it. The first added sheet
    replaces openpyxl's default empty sheet."""

    def __init__(self) -> None:
        self._wb = _OpenpyxlWorkbook()
        self._used_default = False

    def sheet(self, title: str) -> Worksheet:
        if not self._used_default:
            ws = self._wb.active
            ws.title = title
            self._used_default = True
            return ws
        return self._wb.create_sheet(title=title)

    @property
    def raw(self) -> _OpenpyxlWorkbook:
        return self._wb

    def save(self, path: str | Path) -> Path:
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        self._wb.save(p)
        return p


def read_table(path: str | Path, sheet: str | None = None, *, header_row: int = 1) -> list[dict[str, Any]]:
    """Read a sheet back into a list of header-keyed dicts — the independent
    re-check that a generated workbook actually contains what we wrote."""
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    grid = list(ws.iter_rows(values_only=True))
    if not grid:
        return []
    raw = list(grid[header_row - 1])
    # Drop trailing empty header cells — the sheet may be wider than the table
    # (e.g. a merged title banner above it), and those columns aren't real fields.
    while raw and raw[-1] is None:
        raw.pop()
    headers = [str(h) if h is not None else f"col{i}" for i, h in enumerate(raw)]
    out = []
    for r in grid[header_row:]:
        if all(v is None for v in r[: len(headers)]):
            continue
        out.append({headers[i]: r[i] for i in range(min(len(headers), len(r)))})
    return out

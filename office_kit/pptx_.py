"""office_kit.pptx_ — produce professional PowerPoint decks programmatically.

A themed ``Deck`` builder over python-pptx. Every slide is drawn on a blank
layout with consistent placement (a navy title bar + accent rule, a content
area, a footer), so a multi-slide deck looks coherent without hand-tuning each
shape:

  * ``title_slide`` / ``section``      — cover and divider slides;
  * ``bullets``                        — multi-level bullet content (+ speaker notes);
  * ``table``                          — a banded, typed table;
  * ``chart``                          — a native bar/line chart (editable in PPT);
  * ``image``                          — a captioned, aspect-correct image;
  * ``kpis``                           — a row of metric cards;
  * ``read_deck``                      — extract each slide's title + text, so a
    generated deck can be re-opened and independently verified.

16:9, Calibri, one palette. The point is professional output from data, on demand.
"""
from __future__ import annotations

from pathlib import Path
from typing import Sequence

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

# --- palette --------------------------------------------------------------
NAVY = RGBColor(0x1F, 0x4E, 0x78)
ACCENT = RGBColor(0x2E, 0x75, 0xB6)
INK = RGBColor(0x1A, 0x1A, 0x1A)
MUTED = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT = RGBColor(0xF2, 0xF6, 0xFB)
GOOD = RGBColor(0x54, 0x82, 0x35)
BAD = RGBColor(0xC0, 0x00, 0x00)
FONT = "Calibri"

_BLANK = 6  # blank layout index in the default template


class Deck:
    """Build a themed 16:9 deck. Each method appends one slide and returns it."""

    def __init__(self, *, author: str = "StellarRequiem", footer: str = "") -> None:
        self.prs = Presentation()
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        self.author = author
        self.footer = footer

    # -- internals ---------------------------------------------------------
    def _slide(self):
        return self.prs.slides.add_slide(self.prs.slide_layouts[_BLANK])

    def _rect(self, slide, l, t, w, h, fill: RGBColor | None):
        from pptx.enum.shapes import MSO_SHAPE
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
        shp.line.fill.background()
        if fill is None:
            shp.fill.background()
        else:
            shp.fill.solid()
            shp.fill.fore_color.rgb = fill
        shp.shadow.inherit = False
        return shp

    def _text(self, slide, l, t, w, h, text, *, size=18, color=INK, bold=False,
              align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=FONT):
        box = slide.shapes.add_textbox(l, t, w, h)
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        return box

    def _title_bar(self, slide, title: str):
        # accent rule under a navy title
        self._text(slide, Inches(0.55), Inches(0.35), Inches(12.2), Inches(0.9),
                   title, size=28, color=NAVY, bold=True)
        self._rect(slide, Inches(0.6), Inches(1.25), Inches(2.2), Pt(4), ACCENT)
        if self.footer:
            self._text(slide, Inches(0.55), Inches(7.02), Inches(12.2), Inches(0.4),
                       self.footer, size=9, color=MUTED)

    # -- public slides -----------------------------------------------------
    def title_slide(self, title: str, subtitle: str = "", *, notes: str = ""):
        slide = self._slide()
        self._rect(slide, 0, 0, self.prs.slide_width, self.prs.slide_height, NAVY)
        self._rect(slide, Inches(0.0), Inches(4.6), self.prs.slide_width, Pt(3), ACCENT)
        self._text(slide, Inches(0.8), Inches(2.6), Inches(11.7), Inches(1.8),
                   title, size=44, color=WHITE, bold=True)
        if subtitle:
            self._text(slide, Inches(0.85), Inches(4.75), Inches(11.6), Inches(1.0),
                       subtitle, size=20, color=LIGHT)
        self._text(slide, Inches(0.85), Inches(6.7), Inches(11.6), Inches(0.5),
                   self.author, size=12, color=LIGHT)
        self._notes(slide, notes)
        return slide

    def section(self, title: str, *, notes: str = ""):
        slide = self._slide()
        self._rect(slide, 0, 0, self.prs.slide_width, self.prs.slide_height, LIGHT)
        self._rect(slide, 0, Inches(3.25), self.prs.slide_width, Inches(1.0), NAVY)
        self._text(slide, Inches(0.8), Inches(3.25), Inches(11.7), Inches(1.0),
                   title, size=32, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        self._notes(slide, notes)
        return slide

    def bullets(self, title: str, items: Sequence, *, notes: str = ""):
        """``items`` is a list of strings or ``(text, level)`` tuples (level 0..3)."""
        slide = self._slide()
        self._title_bar(slide, title)
        box = slide.shapes.add_textbox(Inches(0.7), Inches(1.6), Inches(12.0), Inches(5.1))
        tf = box.text_frame
        tf.word_wrap = True
        first = True
        for item in items:
            text, level = (item if isinstance(item, tuple) else (item, 0))
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.level = level
            p.space_after = Pt(8)
            run = p.add_run()
            run.text = ("• " if level == 0 else "– ") + str(text)
            run.font.name = FONT
            run.font.size = Pt(20 - 2 * min(level, 3))
            run.font.color.rgb = INK if level == 0 else MUTED
            run.font.bold = level == 0
        self._notes(slide, notes)
        return slide

    def table(self, title: str, headers: Sequence[str], rows: Sequence[Sequence], *,
              notes: str = "", col_widths: Sequence[float] | None = None):
        slide = self._slide()
        self._title_bar(slide, title)
        nrows, ncols = len(rows) + 1, len(headers)
        gtbl = slide.shapes.add_table(
            nrows, ncols, Inches(0.7), Inches(1.65), Inches(11.9), Inches(0.4 * nrows))
        tbl = gtbl.table
        if col_widths:
            total = sum(col_widths)
            for j, w in enumerate(col_widths):
                tbl.columns[j].width = Emu(int(Inches(11.9) * (w / total)))
        for j, h in enumerate(headers):
            cell = tbl.cell(0, j)
            cell.fill.solid(); cell.fill.fore_color.rgb = NAVY
            self._cell_text(cell, str(h), color=WHITE, bold=True)
        for i, row in enumerate(rows):
            for j in range(ncols):
                cell = tbl.cell(i + 1, j)
                cell.fill.solid()
                cell.fill.fore_color.rgb = LIGHT if i % 2 else WHITE
                val = row[j] if j < len(row) else ""
                self._cell_text(cell, _disp(val), color=INK)
        self._notes(slide, notes)
        return slide

    def chart(self, title: str, categories: Sequence[str], series: dict[str, Sequence[float]], *,
              kind: str = "bar", notes: str = ""):
        slide = self._slide()
        self._title_bar(slide, title)
        data = CategoryChartData()
        data.categories = list(categories)
        for name, vals in series.items():
            data.add_series(name, list(vals))
        ctype = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
                 "line": XL_CHART_TYPE.LINE_MARKERS,
                 "barh": XL_CHART_TYPE.BAR_CLUSTERED}.get(kind, XL_CHART_TYPE.COLUMN_CLUSTERED)
        gframe = slide.shapes.add_chart(
            ctype, Inches(0.8), Inches(1.7), Inches(11.7), Inches(5.0), data)
        chart = gframe.chart
        chart.has_legend = len(series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        self._notes(slide, notes)
        return slide

    def kpis(self, title: str, cards: Sequence[tuple[str, str, str]], *, notes: str = ""):
        """``cards`` = list of ``(label, value, note)``."""
        slide = self._slide()
        self._title_bar(slide, title)
        n = len(cards)
        gap = Inches(0.3)
        total_w = Inches(12.0)
        card_w = Emu(int((total_w - gap * (n - 1)) / max(n, 1)))
        left0 = Inches(0.7)
        for k, (label, value, note) in enumerate(cards):
            left = Emu(int(left0 + k * (card_w + gap)))
            self._rect(slide, left, Inches(2.3), card_w, Inches(2.6), LIGHT)
            self._text(slide, left, Inches(2.5), card_w, Inches(0.5),
                       label.upper(), size=12, color=MUTED, bold=True, align=PP_ALIGN.CENTER)
            self._text(slide, left, Inches(3.0), card_w, Inches(1.1),
                       str(value), size=40, color=NAVY, bold=True, align=PP_ALIGN.CENTER,
                       anchor=MSO_ANCHOR.MIDDLE)
            self._text(slide, left, Inches(4.2), card_w, Inches(0.6),
                       note, size=11, color=MUTED, align=PP_ALIGN.CENTER)
        self._notes(slide, notes)
        return slide

    def image(self, title: str, image_path: str | Path, *, caption: str = "", notes: str = ""):
        slide = self._slide()
        self._title_bar(slide, title)
        p = Path(image_path)
        with Image.open(p) as im:
            iw, ih = im.size
        avail_w, avail_h = Inches(11.9), Inches(4.9)
        scale = min(avail_w / iw, avail_h / ih)
        w, h = Emu(int(iw * scale)), Emu(int(ih * scale))
        left = Emu(int((self.prs.slide_width - w) / 2))
        slide.shapes.add_picture(str(p), left, Inches(1.7), w, h)
        if caption:
            self._text(slide, Inches(0.7), Inches(6.7), Inches(11.9), Inches(0.4),
                       caption, size=11, color=MUTED, align=PP_ALIGN.CENTER)
        self._notes(slide, notes)
        return slide

    # -- helpers -----------------------------------------------------------
    def _cell_text(self, cell, text, *, color=INK, bold=False, size=12):
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.1); cell.margin_right = Inches(0.1)
        cell.margin_top = Inches(0.03); cell.margin_bottom = Inches(0.03)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = text
        run.font.name = FONT
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color

    def _notes(self, slide, text: str):
        if text:
            slide.notes_slide.notes_text_frame.text = text

    def save(self, path: str | Path) -> Path:
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(p)
        return p


def _disp(v) -> str:
    if isinstance(v, float):
        return f"{v:,.2f}"
    return str(v) if v is not None else ""


def read_deck(path: str | Path) -> list[dict]:
    """Extract each slide's text — the independent re-check of a generated deck.

    Returns a list of ``{"index", "title", "text": [...], "n_shapes"}``. The first
    non-empty text frame is taken as the title (matches how the builder lays out
    the title bar).
    """
    prs = Presentation(str(path))
    out = []
    for i, slide in enumerate(prs.slides):
        texts = []
        for shp in slide.shapes:
            if shp.has_text_frame and shp.text_frame.text.strip():
                texts.append(shp.text_frame.text.strip())
        out.append({
            "index": i,
            "title": texts[0] if texts else "",
            "text": texts,
            "n_shapes": len(slide.shapes),
        })
    return out

"""Generate decks, then re-open them to confirm: slide count + order, titles,
bullet/table text, speaker notes, and that a native chart is persisted."""
import zipfile

from pptx import Presentation

from office_kit.pptx_ import Deck, read_deck


def _slide0_shapes(path):
    return list(Presentation(str(path)).slides[0].shapes)


def test_deck_slide_count_and_titles(tmp_path):
    deck = Deck(author="X", footer="F")
    deck.title_slide("Cover", "Sub")
    deck.section("Sec")
    deck.bullets("Points", ["a", ("b", 1), "c"])
    deck.table("Tbl", ["H1", "H2"], [["x", 1], ["y", 2]])
    deck.kpis("K", [("L", "5/5", "n")])
    deck.chart("Ch", ["a", "b"], {"s": [1, 2]})
    slides = read_deck(deck.save(tmp_path / "d.pptx"))
    assert len(slides) == 6
    assert [s["title"] for s in slides][:3] == ["Cover", "Sec", "Points"]


def test_bullets_text_present(tmp_path):
    deck = Deck(); deck.bullets("T", ["alpha", "beta"])
    txt = " ".join(read_deck(deck.save(tmp_path / "b.pptx"))[0]["text"])
    assert "alpha" in txt and "beta" in txt


def test_table_cells_written(tmp_path):
    deck = Deck(); deck.table("T", ["A", "B"], [["one", "two"]])
    p = deck.save(tmp_path / "t.pptx")
    tables = [s for s in _slide0_shapes(p) if getattr(s, "has_table", False)]
    assert tables, "no table shape on the slide"
    tbl = tables[0].table
    assert tbl.cell(0, 0).text == "A"
    assert tbl.cell(1, 1).text == "two"


def test_speaker_notes_saved(tmp_path):
    deck = Deck(); deck.bullets("T", ["x"], notes="speaker note here")
    p = deck.save(tmp_path / "n.pptx")
    prs = Presentation(str(p))
    assert "speaker note" in prs.slides[0].notes_slide.notes_text_frame.text


def test_chart_persisted(tmp_path):
    deck = Deck(); deck.chart("C", ["a", "b"], {"s": [1, 2]}, kind="bar")
    p = deck.save(tmp_path / "c.pptx")
    with zipfile.ZipFile(p) as z:
        assert any("chart" in n for n in z.namelist())


def test_image_slide(tmp_path):
    # build a tiny PNG with Pillow, embed it, confirm a picture shape lands
    from PIL import Image
    img = tmp_path / "x.png"
    Image.new("RGB", (40, 20), (46, 117, 182)).save(img)
    deck = Deck(); deck.image("Pic", img, caption="cap")
    p = deck.save(tmp_path / "i.pptx")
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    pics = [s for s in _slide0_shapes(p) if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pics) == 1

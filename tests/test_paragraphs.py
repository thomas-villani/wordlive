"""Paragraph anchors (para:N) + doc.paragraphs collection."""

from __future__ import annotations

import pytest

import wordlive
from wordlive import Paragraph
from wordlive.exceptions import AnchorNotFoundError


def test_paragraphs_len(fake_word):
    with wordlive.attach() as word:
        assert len(word.documents.active.paragraphs) == 3


def test_paragraphs_list_shape(fake_word):
    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    assert [r["anchor_id"] for r in rows] == ["para:1", "para:2", "para:3"]
    assert [r["is_heading"] for r in rows] == [True, False, True]
    assert [r["level"] for r in rows] == [1, 10, 2]
    assert [r["text"] for r in rows] == ["Introduction", "Body text here.", "Risks"]
    # Every row carries the applied style name (default fixture is all Normal).
    assert [r["style"] for r in rows] == ["Normal", "Normal", "Normal"]
    # Offsets are emitted for range:START-END targeting.
    assert (rows[1]["start"], rows[1]["end"]) == (13, 29)


def test_paragraphs_list_surfaces_style_names(fake_word, monkeypatch):
    """`style` distinguishes list items from body text where `level` (10) can't."""
    from tests.conftest import _make_application, _make_document

    doc_com = _make_document(
        paragraphs=[
            {"level": 1, "text": "Accomplishments", "start": 0, "end": 16, "style": "Heading 1"},
            {"level": 10, "text": "Shipped v2", "start": 16, "end": 27, "style": "List Number"},
            {"level": 10, "text": "A closing note.", "start": 27, "end": 43, "style": "Normal"},
        ],
        content="Accomplishments\rShipped v2\rA closing note.\r",
    )
    app = _make_application([doc_com])
    from wordlive import _com as _com_module

    monkeypatch.setattr(_com_module, "get_active_word", lambda: app)

    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    # Both body rows report level 10, but style tells the list item apart.
    assert [r["level"] for r in rows] == [1, 10, 10]
    assert [r["style"] for r in rows] == ["Heading 1", "List Number", "Normal"]


def test_getitem_returns_paragraph(fake_word):
    with wordlive.attach() as word:
        para = word.documents.active.paragraphs[2]
        assert isinstance(para, Paragraph)
        assert para.anchor_id == "para:2"
        assert para.index == 2
        assert para.is_heading is False
        assert para.level == 10
        assert para.text == "Body text here."


def test_heading_paragraph_is_flagged(fake_word):
    with wordlive.attach() as word:
        para = word.documents.active.paragraphs[1]
        assert para.is_heading is True
        assert para.text == "Introduction"


def test_getitem_out_of_range_raises(fake_word):
    with wordlive.attach() as word:
        with pytest.raises(AnchorNotFoundError) as exc_info:
            _ = word.documents.active.paragraphs[99]
    assert exc_info.value.kind == "paragraph"


def test_getitem_bool_rejected(fake_word):
    with wordlive.attach() as word:
        with pytest.raises(TypeError):
            _ = word.documents.active.paragraphs[True]


def test_iterate_yields_paragraphs(fake_word):
    with wordlive.attach() as word:
        ids = [p.anchor_id for p in word.documents.active.paragraphs]
    assert ids == ["para:1", "para:2", "para:3"]


def test_anchor_by_id_resolves_para(fake_word):
    with wordlive.attach() as word:
        anchor = word.documents.active.anchor_by_id("para:2")
        assert isinstance(anchor, Paragraph)
        assert anchor.text == "Body text here."


def test_anchor_by_id_para_bad_index_raises_on_use(fake_word):
    with wordlive.attach() as word:
        anchor = word.documents.active.anchor_by_id("para:99")
        with pytest.raises(AnchorNotFoundError) as exc_info:
            _ = anchor.text
    assert exc_info.value.kind == "paragraph"


def test_para_and_heading_share_index_space(fake_word):
    with wordlive.attach() as word:
        doc = word.documents.active
        # para:1 and heading:1 are the same heading paragraph.
        assert doc.anchor_by_id("para:1").text == doc.anchor_by_id("heading:1").text


def test_at_maps_offset_to_paragraph(fake_word):
    with wordlive.attach() as word:
        doc = word.documents.active
        assert doc.paragraphs.at(0).anchor_id == "para:1"
        assert doc.paragraphs.at(15).anchor_id == "para:2"
        assert doc.paragraphs.at(9999) is None


def test_set_text_preserves_trailing_mark(fake_word):
    with wordlive.attach() as word:
        doc = word.documents.active
        doc.paragraphs[2].set_text("Rewritten")
        # para:2 spans 13-29; the inner write targets 13-28 (mark preserved).
        assert doc.com.Range(13, 28).Text == "Rewritten"


def test_insert_paragraph_after_on_paragraph(fake_word):
    with wordlive.attach() as word:
        doc = word.documents.active
        doc.paragraphs[1].insert_paragraph_after("New body")
        # para:1 (Introduction) ends at 13; new paragraph lands there.
        assert doc.com.Range(13, 13).Text == "New body\r"


def test_apply_style_inherited_on_paragraph(fake_word):
    with wordlive.attach() as word:
        doc = word.documents.active
        # Inherited from Anchor — validates the style then writes Range.Style.
        doc.paragraphs[2].apply_style("Heading 2")
        assert doc.paragraphs[2]._range().Style == doc.com.Styles("Heading 2")


# --- list(): cell styles and the row flags --------------------------------------


def test_paragraphs_list_reads_the_paragraph_style_not_the_table_style(fake_word):
    # On a table cell Word's Range.Style is the *table* style; the paragraph's
    # own style is what callers feed back into apply_style.
    para = fake_word.ActiveDocument.Paragraphs._items[1]
    para.Range.Style.NameLocal = "Grid Table 4 - Accent 1"
    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    assert rows[1]["style"] == "Normal"


def test_paragraphs_list_flags_row_end_marks_but_not_empty_cells(fake_word):
    items = fake_word.ActiveDocument.Paragraphs._items
    items[1].Range.Text = "\r\x07"  # an end-of-row mark: belongs to no cell
    items[1].Range.Cells.Count = 0
    items[2].Range.Text = "\r\x07"  # an empty cell reads the same
    items[2].Range.Cells.Count = 1
    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    assert rows[1].get("is_row_end") is True and rows[1]["text"] == ""
    assert "is_row_end" not in rows[2]
    assert "is_row_end" not in rows[0]


def test_paragraphs_list_flags_display_equations_and_cleans_their_text(fake_word):
    from tests.conftest import _FakeDocOMaths, _make_range

    doc_com = fake_word.ActiveDocument
    body = doc_com.Paragraphs._items[1]  # para:2 spans 13-29
    body.Range.Text = "𝐿=10\r\rlog\r10 \r"
    doc_com.OMaths = _FakeDocOMaths([{"start": 13, "end": 27}], _make_range)
    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    assert rows[1].get("is_equation") is True
    assert rows[1]["text"] == "𝐿=10log10 "  # structure marks gone
    assert "is_equation" not in rows[0]


def test_paragraphs_list_inline_math_is_not_a_display_equation(fake_word):
    # The default fixture seeds a short math zone inside para:2's sentence.
    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    assert all("is_equation" not in r for r in rows)


def test_paragraphs_list_flags_framed_paragraphs(fake_word):
    from tests.conftest import _FakeDocOMaths, _make_range

    doc_com = fake_word.ActiveDocument
    # Any Count/Item(i).Range collection works; reuse the OMaths fake's shape.
    doc_com.Frames = _FakeDocOMaths([{"start": 13, "end": 14}], _make_range)
    with wordlive.attach() as word:
        rows = word.documents.active.paragraphs.list()
    assert rows[1].get("in_frame") is True
    assert "in_frame" not in rows[0] and "in_frame" not in rows[2]

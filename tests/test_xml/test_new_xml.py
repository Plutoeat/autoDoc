"""Tests for the new XML builder modules: footnote, bookmark, hyperlink, comment, background."""
import pytest
from lxml import etree
from autodoc.xml.namespaces import qn
from autodoc.xml.footnote_xml import build_footnote, build_footnote_reference, build_endnote, build_endnote_reference
from autodoc.xml.bookmark_xml import build_bookmark_start, build_bookmark_end
from autodoc.xml.hyperlink_xml import build_hyperlink_external, build_hyperlink_bookmark
from autodoc.xml.comment_xml import build_comment, build_comment_range_start, build_comment_range_end, build_comment_reference
from autodoc.xml.background_xml import build_page_background


class TestFootnoteXml:
    def test_build_footnote_produces_element(self):
        fn = build_footnote(1, "Footnote text")
        assert fn.tag == qn('w:footnote')
        assert fn.get(qn('w:id')) == '1'

    def test_build_footnote_contains_text(self):
        fn = build_footnote(1, "Hello footnote")
        # Find the text run
        texts = fn.findall(f'.//{qn("w:t")}')
        assert len(texts) > 0
        all_text = ''.join(t.text or '' for t in texts)
        assert "Hello footnote" in all_text

    def test_build_footnote_with_style(self):
        fn = build_footnote(2, "Styled footnote", style="CustomFootnote")
        pstyle = fn.find(f'.//{qn("w:pStyle")}')
        assert pstyle is not None
        assert pstyle.get(qn('w:val')) == 'CustomFootnote'

    def test_build_footnote_reference(self):
        ref = build_footnote_reference(3)
        assert ref.tag == qn('w:r')
        fn_ref = ref.find(qn('w:footnoteReference'))
        assert fn_ref is not None
        assert fn_ref.get(qn('w:id')) == '3'

    def test_build_endnote(self):
        en = build_endnote(1, "Endnote text")
        assert en.tag == qn('w:endnote')
        assert en.get(qn('w:id')) == '1'

    def test_build_endnote_reference(self):
        ref = build_endnote_reference(2)
        en_ref = ref.find(qn('w:endnoteReference'))
        assert en_ref is not None
        assert en_ref.get(qn('w:id')) == '2'


class TestBookmarkXml:
    def test_build_bookmark_start(self):
        bk = build_bookmark_start("myBookmark", bookmark_id=10)
        assert bk.tag == qn('w:bookmarkStart')
        assert bk.get(qn('w:id')) == '10'
        assert bk.get(qn('w:name')) == 'myBookmark'

    def test_build_bookmark_end(self):
        bk = build_bookmark_end(10)
        assert bk.tag == qn('w:bookmarkEnd')
        assert bk.get(qn('w:id')) == '10'

    def test_bookmark_start_auto_id(self):
        bk = build_bookmark_start("autoId")
        assert bk.get(qn('w:id')) is not None
        assert bk.get(qn('w:name')) == 'autoId'


class TestHyperlinkXml:
    def test_build_hyperlink_external(self):
        hl = build_hyperlink_external("rId5", "Click me")
        assert hl.tag == qn('w:hyperlink')
        assert hl.get(qn('r:id')) == 'rId5'
        # Check text
        t_elem = hl.find(f'.//{qn("w:t")}')
        assert t_elem is not None
        assert t_elem.text == "Click me"
        # Check Hyperlink style
        rstyle = hl.find(f'.//{qn("w:rStyle")}')
        assert rstyle is not None
        assert rstyle.get(qn('w:val')) == 'Hyperlink'

    def test_build_hyperlink_bookmark(self):
        hl = build_hyperlink_bookmark("section1", "Go to Section 1")
        assert hl.tag == qn('w:hyperlink')
        assert hl.get(qn('w:anchor')) == 'section1'
        t_elem = hl.find(f'.//{qn("w:t")}')
        assert t_elem is not None
        assert t_elem.text == "Go to Section 1"


class TestCommentXml:
    def test_build_comment(self):
        c = build_comment(1, "Review this", author="Alice", date="2026-01-01T00:00:00Z")
        assert c.tag == qn('w:comment')
        assert c.get(qn('w:id')) == '1'
        assert c.get(qn('w:author')) == 'Alice'
        assert c.get(qn('w:date')) == '2026-01-01T00:00:00Z'
        t_elem = c.find(f'.//{qn("w:t")}')
        assert t_elem is not None
        assert t_elem.text == "Review this"

    def test_build_comment_without_optional_fields(self):
        c = build_comment(2, "Simple comment")
        assert c.get(qn('w:id')) == '2'
        assert c.get(qn('w:author')) is None  # Empty string author not set
        assert c.get(qn('w:date')) is None

    def test_build_comment_range_start(self):
        elem = build_comment_range_start(5)
        assert elem.tag == qn('w:commentRangeStart')
        assert elem.get(qn('w:id')) == '5'

    def test_build_comment_range_end(self):
        elem = build_comment_range_end(5)
        assert elem.tag == qn('w:commentRangeEnd')
        assert elem.get(qn('w:id')) == '5'

    def test_build_comment_reference(self):
        ref = build_comment_reference(7)
        assert ref.tag == qn('w:r')
        cr = ref.find(qn('w:commentReference'))
        assert cr is not None
        assert cr.get(qn('w:id')) == '7'


class TestBackgroundXml:
    def test_build_page_background(self):
        bg = build_page_background("F0F0F0")
        assert bg.tag == qn('w:background')
        assert bg.get(qn('w:color')) == 'F0F0F0'

    def test_build_page_background_different_color(self):
        bg = build_page_background("FF0000")
        assert bg.get(qn('w:color')) == 'FF0000'

"""Tests for new XML builder modules (ruby, form_field, shape, sdt, revision)."""
from lxml import etree

from autodoc.xml.namespaces import qn
from autodoc.xml.ruby_xml import build_ruby
from autodoc.xml.form_field_xml import build_form_text_field, build_form_checkbox, build_form_dropdown
from autodoc.xml.shape_xml import build_shape
from autodoc.xml.sdt_xml import build_sdt
from autodoc.xml.revision_xml import build_insertion, build_deletion


# ── Ruby XML ─────────────────────────────────────────────────────────

class TestRubyXml:
    def test_build_ruby_structure(self):
        elem = build_ruby("汉字", "hànzì")
        assert elem.tag == qn("w:ruby")
        # Should have rubyPr, rt, rubyBase children
        children_tags = [c.tag for c in elem]
        assert qn("w:rubyPr") in children_tags
        assert qn("w:rt") in children_tags
        assert qn("w:rubyBase") in children_tags

    def test_build_ruby_text_content(self):
        elem = build_ruby("字", "zì", ruby_size_half_points=14)
        # Ruby annotation text
        rt = elem.find(qn("w:rt"))
        t_elem = rt.find(f".//{qn('w:t')}")
        assert t_elem.text == "zì"
        # Base text
        rb = elem.find(qn("w:rubyBase"))
        t_base = rb.find(f".//{qn('w:t')}")
        assert t_base.text == "字"

    def test_build_ruby_properties(self):
        elem = build_ruby("测", "cè", ruby_align="right")
        rpr = elem.find(qn("w:rubyPr"))
        align = rpr.find(qn("w:rubyAlign"))
        assert align.get(qn("w:val")) == "right"


# ── Form Field XML ──────────────────────────────────────────────────

class TestFormFieldXml:
    def test_build_form_text_field_returns_runs(self):
        runs = build_form_text_field(name="field1", default="hello")
        assert isinstance(runs, list)
        assert len(runs) == 5  # begin, instr, separate, text, end
        # All should be w:r elements
        for r in runs:
            assert r.tag == qn("w:r")

    def test_build_form_text_field_begin_has_ffdata(self):
        runs = build_form_text_field(name="myfield", default="val")
        fld_char = runs[0].find(qn("w:fldChar"))
        assert fld_char is not None
        assert fld_char.get(qn("w:fldCharType")) == "begin"
        ff_data = fld_char.find(qn("w:ffData"))
        assert ff_data is not None
        name_elem = ff_data.find(qn("w:name"))
        assert name_elem.get(qn("w:val")) == "myfield"

    def test_build_form_checkbox(self):
        runs = build_form_checkbox(name="cb1", checked=True)
        assert isinstance(runs, list)
        assert len(runs) == 4  # begin, instr, separate, end
        instr = runs[1].find(qn("w:instrText"))
        assert "FORMCHECKBOX" in instr.text

    def test_build_form_dropdown(self):
        runs = build_form_dropdown(name="dd1", options=["A", "B", "C"], default="A")
        assert isinstance(runs, list)
        assert len(runs) == 5
        instr = runs[1].find(qn("w:instrText"))
        assert "FORMDROPDOWN" in instr.text
        # Verify options in ffData
        fld_char = runs[0].find(qn("w:fldChar"))
        dd_list = fld_char.find(f".//{qn('w:ddList')}")
        entries = dd_list.findall(qn("w:listEntry"))
        assert len(entries) == 3


# ── Shape XML ────────────────────────────────────────────────────────

class TestShapeXml:
    def test_build_shape_produces_drawing(self):
        elem = build_shape(shape_type="rect", width_cm=4.0, height_cm=3.0)
        assert elem.tag == qn("w:drawing")

    def test_build_shape_preset(self):
        elem = build_shape(shape_type="ellipse")
        # Find the preset geometry element
        prst_geom = elem.find(f".//{qn('a:prstGeom')}")
        assert prst_geom is not None
        assert prst_geom.get("prst") == "ellipse"

    def test_build_shape_with_fill(self):
        elem = build_shape(shape_type="rect", fill_color="FF0000")
        solid_fill = elem.find(f".//{qn('a:solidFill')}")
        assert solid_fill is not None
        srgb = solid_fill.find(qn("a:srgbClr"))
        assert srgb.get("val") == "FF0000"

    def test_build_shape_with_text(self):
        elem = build_shape(shape_type="rect", text="Hello")
        t_elem = elem.find(f".//{qn('w:t')}")
        assert t_elem is not None
        assert t_elem.text == "Hello"


# ── SDT (Content Control) XML ────────────────────────────────────────

class TestSdtXml:
    def test_build_sdt_plain_text(self):
        elem = build_sdt(sdt_type="plain_text", tag="name", title="Name", text="John")
        assert elem.tag == qn("w:sdt")
        sdt_pr = elem.find(qn("w:sdtPr"))
        assert sdt_pr is not None
        # Should have w:text element for plain_text type
        text_marker = sdt_pr.find(qn("w:text"))
        assert text_marker is not None
        # Check tag and alias
        assert sdt_pr.find(qn("w:tag")).get(qn("w:val")) == "name"
        assert sdt_pr.find(qn("w:alias")).get(qn("w:val")) == "Name"

    def test_build_sdt_dropdown(self):
        elem = build_sdt(sdt_type="dropdown", options=["Yes", "No"])
        sdt_pr = elem.find(qn("w:sdtPr"))
        dd = sdt_pr.find(qn("w:dropDownList"))
        assert dd is not None
        items = dd.findall(qn("w:listItem"))
        assert len(items) == 2
        assert items[0].get(qn("w:displayText")) == "Yes"

    def test_build_sdt_content_text(self):
        elem = build_sdt(sdt_type="plain_text", text="sample")
        sdt_content = elem.find(qn("w:sdtContent"))
        t_elem = sdt_content.find(f".//{qn('w:t')}")
        assert t_elem.text == "sample"


# ── Revision XML ─────────────────────────────────────────────────────

class TestRevisionXml:
    def test_build_insertion(self):
        elem = build_insertion("added text", author="Author1", date="2026-01-01T00:00:00Z")
        assert elem.tag == qn("w:ins")
        assert elem.get(qn("w:author")) == "Author1"
        assert elem.get(qn("w:date")) == "2026-01-01T00:00:00Z"
        t_elem = elem.find(f".//{qn('w:t')}")
        assert t_elem.text == "added text"

    def test_build_deletion(self):
        elem = build_deletion("removed text", author="Author2", date="2026-02-01T00:00:00Z")
        assert elem.tag == qn("w:del")
        assert elem.get(qn("w:author")) == "Author2"
        del_text = elem.find(f".//{qn('w:delText')}")
        assert del_text is not None
        assert del_text.text == "removed text"

    def test_insertion_has_revision_id(self):
        elem = build_insertion("test")
        assert elem.get(qn("w:id")) is not None

    def test_deletion_has_revision_id(self):
        elem = build_deletion("test")
        assert elem.get(qn("w:id")) is not None

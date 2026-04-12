"""Footnote and endnote builder.

Implements footnotes/endnotes by manipulating the document's XML parts directly.
python-docx does not expose a footnotes API, so we:
1. Ensure the footnotes/endnotes part exists in the package
2. Add footnote/endnote XML elements to the appropriate part
3. Insert reference runs into the current paragraph

Limitation: If the footnotes part cannot be created (e.g., due to python-docx
internals changing), we fall back to a simplified inline approach that adds
superscript reference markers and collects footnote text for a "Footnotes"
section appended at the end.
"""
from __future__ import annotations

from lxml import etree

from autodoc.builders.base import BaseBuilder
from autodoc.core.context import BuildContext
from autodoc.xml.footnote_xml import (
    build_footnote, build_footnote_reference,
    build_endnote, build_endnote_reference,
)
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import make_element, sub_element


# Content types for footnotes/endnotes parts
_FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
_ENDNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"

_FOOTNOTES_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
_ENDNOTES_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"


class FootnoteBuilder(BaseBuilder):
    """Builds footnotes and endnotes."""

    _footnote_id = 1  # 0 is reserved for separator
    _endnote_id = 1

    def build_footnote(self, context: BuildContext, config) -> None:
        """Add a footnote to the document.

        Inserts footnote reference in the current paragraph and adds
        footnote content to the footnotes part.
        """
        fn_id = FootnoteBuilder._footnote_id
        FootnoteBuilder._footnote_id += 1

        doc = context.document.doc

        # Try the proper XML approach first
        success = self._try_add_footnote_xml(doc, fn_id, config.text, config.style)

        if success:
            # Add footnote reference to last paragraph
            paragraphs = doc.paragraphs
            if paragraphs:
                last_p = paragraphs[-1]
                ref_run = build_footnote_reference(fn_id)
                last_p._element.append(ref_run)
        else:
            # Fallback: add inline reference marker and store footnote text
            self._add_inline_footnote(context, fn_id, config.text)

    def build_endnote(self, context: BuildContext, config) -> None:
        """Add an endnote to the document."""
        en_id = FootnoteBuilder._endnote_id
        FootnoteBuilder._endnote_id += 1

        doc = context.document.doc

        # Try the proper XML approach first
        success = self._try_add_endnote_xml(doc, en_id, config.text, config.style)

        if success:
            # Add endnote reference to last paragraph
            paragraphs = doc.paragraphs
            if paragraphs:
                last_p = paragraphs[-1]
                ref_run = build_endnote_reference(en_id)
                last_p._element.append(ref_run)
        else:
            # Fallback: inline reference marker
            self._add_inline_footnote(context, en_id, config.text, is_endnote=True)

    def _try_add_footnote_xml(self, doc, fn_id: int, text: str,
                               style: str | None) -> bool:
        """Try to add footnote XML to the footnotes part.

        Returns True on success, False if fallback is needed.
        """
        try:
            footnotes_part = self._get_or_create_footnotes_part(doc)
            if footnotes_part is None:
                return False

            fn_element = build_footnote(fn_id, text, style)
            footnotes_part.append(fn_element)
            return True
        except Exception:
            return False

    def _try_add_endnote_xml(self, doc, en_id: int, text: str,
                              style: str | None) -> bool:
        """Try to add endnote XML to the endnotes part.

        Returns True on success, False if fallback is needed.
        """
        try:
            endnotes_part = self._get_or_create_endnotes_part(doc)
            if endnotes_part is None:
                return False

            en_element = build_endnote(en_id, text, style)
            endnotes_part.append(en_element)
            return True
        except Exception:
            return False

    def _get_or_create_footnotes_part(self, doc) -> etree._Element | None:
        """Get the footnotes XML root element, creating the part if needed."""
        package = doc.part.package
        main_part = doc.part

        # Check if footnotes part already exists via relationships
        for rel in main_part.rels.values():
            if rel.reltype == _FOOTNOTES_REL_TYPE:
                # Found existing footnotes part
                return rel.target_part.element

        # Need to create the footnotes part
        try:
            from docx.opc.part import Part
            from docx.opc.packuri import PackURI

            # Build minimal footnotes XML with separator footnote (id=0)
            footnotes_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
                ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<w:footnote w:type="separator" w:id="0">'
                '<w:p><w:r><w:separator/></w:r></w:p>'
                '</w:footnote>'
                '<w:footnote w:type="continuationSeparator" w:id="-1">'
                '<w:p><w:r><w:continuationSeparator/></w:r></w:p>'
                '</w:footnote>'
                '</w:footnotes>'
            )
            fn_part_uri = PackURI("/word/footnotes.xml")
            fn_part = Part(
                fn_part_uri, _FOOTNOTES_CT,
                footnotes_xml.encode("utf-8"), package
            )
            main_part.relate_to(fn_part, _FOOTNOTES_REL_TYPE)
            return fn_part.element
        except Exception:
            return None

    def _get_or_create_endnotes_part(self, doc) -> etree._Element | None:
        """Get the endnotes XML root element, creating the part if needed."""
        main_part = doc.part
        package = doc.part.package

        # Check if endnotes part already exists
        for rel in main_part.rels.values():
            if rel.reltype == _ENDNOTES_REL_TYPE:
                return rel.target_part.element

        try:
            from docx.opc.part import Part
            from docx.opc.packuri import PackURI

            endnotes_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
                ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<w:endnote w:type="separator" w:id="0">'
                '<w:p><w:r><w:separator/></w:r></w:p>'
                '</w:endnote>'
                '<w:endnote w:type="continuationSeparator" w:id="-1">'
                '<w:p><w:r><w:continuationSeparator/></w:r></w:p>'
                '</w:endnote>'
                '</w:endnotes>'
            )
            en_part_uri = PackURI("/word/endnotes.xml")
            en_part = Part(
                en_part_uri, _ENDNOTES_CT,
                endnotes_xml.encode("utf-8"), package
            )
            main_part.relate_to(en_part, _ENDNOTES_REL_TYPE)
            return en_part.element
        except Exception:
            return None

    def _add_inline_footnote(self, context: BuildContext, note_id: int,
                              text: str, is_endnote: bool = False) -> None:
        """Fallback: add superscript reference marker and store note text.

        The collected notes are stored on context.plugin_data so that a
        post-processing step can append them as a 'Footnotes' or 'Endnotes'
        section at the end of the document.
        """
        doc = context.document.doc
        paragraphs = doc.paragraphs
        if not paragraphs:
            return

        last_p = paragraphs[-1]
        # Add superscript reference marker like [1]
        marker_run = last_p.add_run(f"[{note_id}]")
        marker_run.font.superscript = True
        from docx.shared import Pt
        marker_run.font.size = Pt(8)

        # Store the note text for later rendering
        key = "endnotes" if is_endnote else "footnotes"
        if key not in context.plugin_data:
            context.plugin_data[key] = []
        context.plugin_data[key].append({"id": note_id, "text": text})

"""Wrapper around python-docx Document with extended XML access."""
from __future__ import annotations
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT


class AutoDocDocument:
    """Wraps a python-docx Document with extended capabilities."""

    def __init__(self, doc=None):
        self._doc = doc or Document()

    @property
    def doc(self) -> Document:
        return self._doc

    @property
    def body(self):
        """Access the document body XML element."""
        return self._doc.element.body

    @property
    def sections(self):
        return self._doc.sections

    def add_paragraph(self, text: str = "", style: str | None = None):
        return self._doc.add_paragraph(text, style)

    def add_table(self, rows: int, cols: int, style: str | None = None):
        return self._doc.add_table(rows, cols, style)

    def add_section(self, start_type=None):
        from docx.enum.section import WD_SECTION_START
        return self._doc.add_section(start_type or WD_SECTION_START.NEW_PAGE)

    def add_picture(self, image_path, width=None, height=None):
        """Add an inline picture. Returns the run containing the picture."""
        paragraph = self._doc.add_paragraph()
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        run.add_picture(image_path, width=width, height=height)
        return paragraph

    def get_or_create_numbering_part(self):
        """Ensure the numbering part exists and return it."""
        # python-docx may not have a numbering part by default
        from docx.opc.part import Part
        numbering_part = self._doc.part.numbering_part
        return numbering_part

    def save(self, path: str):
        self._doc.save(path)

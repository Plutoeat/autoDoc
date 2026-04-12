"""Watermark post-processor plugin."""
from autodoc.plugins.base import PostProcessorPlugin


class WatermarkPlugin(PostProcessorPlugin):
    @property
    def name(self) -> str:
        return "watermark"

    def process(self, file_path: str, text: str = "DRAFT", **kwargs) -> str:
        """Add a text watermark to all sections of the document."""
        from docx import Document
        from autodoc.xml.watermark_xml import build_text_watermark

        doc = Document(file_path)
        for section in doc.sections:
            header = section.header
            header.is_linked_to_previous = False
            p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            wm_run = build_text_watermark(text, **kwargs)
            p._element.append(wm_run)
        doc.save(file_path)
        return file_path

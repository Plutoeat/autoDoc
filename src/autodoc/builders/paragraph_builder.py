"""Paragraph builder: creates and formats paragraphs with runs."""
from __future__ import annotations

from docx.shared import Pt, RGBColor
from docx.enum.text import WD_LINE_SPACING

from autodoc.core.context import BuildContext
from autodoc.schema.models import ParagraphBlock, ParagraphFormatConfig, FontConfig, RunConfig
from autodoc.units import (
    get_font_size, get_alignment, get_spacing_rule, get_underline, get_color,
)
from autodoc.xml.namespaces import qn
from autodoc.xml.helpers import sub_element, set_val
from autodoc.xml import border_xml, text_effects_xml
from autodoc.xml.bookmark_xml import build_bookmark_start, build_bookmark_end, build_cross_reference
from autodoc.xml.hyperlink_xml import build_hyperlink_external, build_hyperlink_bookmark
from autodoc.builders.base import BaseBuilder


class ParagraphBuilder(BaseBuilder):
    """Creates and formats document paragraphs."""

    def build(self, context: BuildContext, config: ParagraphBlock):
        """Build a paragraph from config.

        Args:
            context: The current build context.
            config: Paragraph block configuration.

        Returns:
            The created python-docx Paragraph object.
        """
        doc = context.document

        if config.runs:
            # Create empty paragraph, then add runs individually
            paragraph = doc.add_paragraph("", config.style if config.style != "Normal" else None)
            for run_cfg in config.runs:
                p_elem = paragraph._element

                # --- Bookmark start ---
                bookmark_id = None
                if run_cfg.bookmark:
                    from autodoc.xml.bookmark_xml import _next_bookmark_id
                    bookmark_id = _next_bookmark_id()
                    bm_start = build_bookmark_start(run_cfg.bookmark.name, bookmark_id)
                    p_elem.append(bm_start)

                # --- Ruby annotation (replaces normal run) ---
                if run_cfg.ruby:
                    ruby_cfg = run_cfg.ruby
                    from lxml import etree
                    from autodoc.xml.helpers import make_element
                    ruby_elem = make_element('w:ruby')
                    # Ruby properties
                    ruby_pr = sub_element(ruby_elem, 'w:rubyPr')
                    set_val(ruby_pr, 'w:rubyAlign', ruby_cfg.ruby_align)
                    set_val(ruby_pr, 'w:hps', str(int(ruby_cfg.ruby_size * 20)))
                    # Ruby text (rt)
                    rt = sub_element(ruby_elem, 'w:rt')
                    rt_r = sub_element(rt, 'w:r')
                    rt_t = sub_element(rt_r, 'w:t')
                    rt_t.text = ruby_cfg.ruby_text
                    # Ruby base (rubyBase)
                    rb = sub_element(ruby_elem, 'w:rubyBase')
                    rb_r = sub_element(rb, 'w:r')
                    rb_t = sub_element(rb_r, 'w:t')
                    rb_t.text = ruby_cfg.base_text
                    # Wrap in a run
                    wrapper_r = make_element('w:r')
                    wrapper_r.append(ruby_elem)
                    p_elem.append(wrapper_r)
                # --- Cross-reference (replaces normal run) ---
                elif run_cfg.cross_ref:
                    ref_elements = build_cross_reference(
                        run_cfg.cross_ref.bookmark_name,
                        run_cfg.cross_ref.display_text,
                    )
                    for elem in ref_elements:
                        p_elem.append(elem)
                # --- Hyperlink URL (wraps run in hyperlink element) ---
                elif run_cfg.url:
                    # Register the external relationship on the document part
                    r_id = doc.doc.part.relate_to(
                        run_cfg.url,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                        is_external=True,
                    )
                    hyperlink = build_hyperlink_external(r_id, run_cfg.text)
                    # Apply font formatting to the run inside the hyperlink
                    if run_cfg.font:
                        hl_runs = hyperlink.findall(qn('w:r'))
                        if hl_runs:
                            # Create a temporary python-docx run to apply formatting
                            from docx.text.run import Run
                            tmp_run = Run(hl_runs[0], paragraph)
                            self.apply_run_format(tmp_run, run_cfg.font)
                    p_elem.append(hyperlink)
                else:
                    # --- Normal run ---
                    run = paragraph.add_run(run_cfg.text)
                    if run_cfg.font:
                        self.apply_run_format(run, run_cfg.font)

                # --- Bookmark end ---
                if run_cfg.bookmark and bookmark_id is not None:
                    bm_end = build_bookmark_end(bookmark_id)
                    p_elem.append(bm_end)
        else:
            paragraph = doc.add_paragraph(config.text or "", config.style if config.style else None)

        # Apply alignment
        if config.alignment:
            paragraph.alignment = get_alignment(config.alignment)

        # Apply format overrides
        if config.override:
            font_config = None
            # Try to get font config from first run or style
            if config.runs and config.runs[0].font:
                font_config = config.runs[0].font
            self.apply_format(paragraph, config.override, font_config)

        return paragraph

    def apply_format(self, paragraph, fmt: ParagraphFormatConfig,
                     font_config: FontConfig | None = None) -> None:
        """Apply paragraph formatting to an existing paragraph.

        Args:
            paragraph: A python-docx Paragraph object.
            fmt: Paragraph format configuration.
            font_config: Optional font config for computing relative values
                         like first_line_indent with "2chars".
        """
        pf = paragraph.paragraph_format

        # Alignment
        if fmt.alignment:
            pf.alignment = get_alignment(fmt.alignment)

        # Indentation
        if fmt.left_indent:
            pf.left_indent = Pt(fmt.left_indent)
        if fmt.right_indent:
            pf.right_indent = Pt(fmt.right_indent)

        # First line indent
        if fmt.first_line_indent:
            if fmt.first_line_indent is True or fmt.first_line_indent == "2chars":
                font_size = 12  # default
                if font_config and font_config.size is not None:
                    font_size = get_font_size(font_config.size)
                pf.first_line_indent = Pt(font_size * 2)
            elif isinstance(fmt.first_line_indent, (int, float)):
                pf.first_line_indent = Pt(fmt.first_line_indent)

        # Hanging indent
        if fmt.hanging_indent is not None:
            pf.first_line_indent = Pt(-fmt.hanging_indent)

        # Spacing
        if fmt.space_before:
            pf.space_before = Pt(fmt.space_before)
        if fmt.space_after:
            pf.space_after = Pt(fmt.space_after)

        # Line spacing
        if fmt.line_spacing_rule:
            rule = get_spacing_rule(fmt.line_spacing_rule)
            pf.line_spacing_rule = rule
            if fmt.line_spacing is not None:
                if rule in (WD_LINE_SPACING.EXACTLY, WD_LINE_SPACING.AT_LEAST):
                    pf.line_spacing = Pt(fmt.line_spacing)
                elif rule == WD_LINE_SPACING.MULTIPLE:
                    pf.line_spacing = fmt.line_spacing
                else:
                    pf.line_spacing = fmt.line_spacing

        # Keep with next / Keep together / Page break before / Widow orphan
        if fmt.keep_with_next:
            pf.keep_with_next = True
        if fmt.keep_together:
            pf.keep_together = True
        if fmt.page_break_before:
            pf.page_break_before = True
        pf.widow_control = fmt.widow_orphan_control

        # Outline level via XML
        if fmt.outline_level is not None:
            ppr = paragraph._element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(paragraph._element, 'w:pPr')
            set_val(ppr, 'w:outlineLvl', str(fmt.outline_level))

        # Borders
        if fmt.borders:
            borders_dict = {}
            for side in ('top', 'bottom', 'left', 'right', 'between'):
                border_cfg = getattr(fmt.borders, side, None)
                if border_cfg is not None:
                    borders_dict[side] = {
                        'style': border_cfg.style,
                        'width': border_cfg.width,
                        'color': border_cfg.color,
                        'spacing': border_cfg.spacing,
                    }
            if borders_dict:
                ppr = paragraph._element.find(qn('w:pPr'))
                if ppr is None:
                    ppr = sub_element(paragraph._element, 'w:pPr')
                pbdr = border_xml.build_paragraph_borders(borders_dict)
                ppr.append(pbdr)

        # Shading
        if fmt.shading:
            ppr = paragraph._element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(paragraph._element, 'w:pPr')
            shd = border_xml.build_shading(fmt.shading)
            ppr.append(shd)

        # Drop cap
        if fmt.drop_cap:
            ppr = paragraph._element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(paragraph._element, 'w:pPr')
            frame_attrib = {
                qn('w:dropCap'): fmt.drop_cap,
                qn('w:lines'): str(fmt.drop_cap_lines),
                qn('w:wrap'): 'around',
            }
            sub_element(ppr, 'w:framePr', frame_attrib)

        # Suppress hyphenation
        if fmt.suppress_hyphenation:
            ppr = paragraph._element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(paragraph._element, 'w:pPr')
            sub_element(ppr, 'w:suppressAutoHyphens')

        # Bidi
        if fmt.bidi:
            ppr = paragraph._element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(paragraph._element, 'w:pPr')
            sub_element(ppr, 'w:bidi')

        # Tab stops
        if fmt.tab_stops:
            ppr = paragraph._element.find(qn('w:pPr'))
            if ppr is None:
                ppr = sub_element(paragraph._element, 'w:pPr')
            tabs = sub_element(ppr, 'w:tabs')
            for ts in fmt.tab_stops:
                attrib = {
                    qn('w:val'): ts.alignment,
                    qn('w:pos'): str(int(ts.position * 20)),
                }
                if ts.leader and ts.leader != "none":
                    attrib[qn('w:leader')] = ts.leader
                sub_element(tabs, 'w:tab', attrib)

    def apply_run_format(self, run, font_config: FontConfig) -> None:
        """Apply font/character formatting to a run.

        Args:
            run: A python-docx Run object.
            font_config: Font configuration to apply.
        """
        font = run.font

        # Font names
        if font_config.en:
            font.name = font_config.en
        elif font_config.cn:
            font.name = font_config.cn

        # Font size
        if font_config.size is not None:
            font.size = Pt(get_font_size(font_config.size))

        # Bold / Italic
        if font_config.bold:
            font.bold = True
        if font_config.italic:
            font.italic = True

        # Underline
        if font_config.underline:
            font.underline = get_underline(font_config.underline)

        # Color
        if font_config.color:
            color = get_color(font_config.color)
            if color is not None:
                font.color.rgb = color

        # Strikethrough
        if font_config.strikethrough:
            font.strike = True

        # Superscript / Subscript
        if font_config.superscript:
            font.superscript = True
        if font_config.subscript:
            font.subscript = True

        # Highlight
        if font_config.highlight:
            try:
                from docx.enum.text import WD_COLOR_INDEX
                highlight_map = {
                    "yellow": WD_COLOR_INDEX.YELLOW,
                    "green": WD_COLOR_INDEX.BRIGHT_GREEN,
                    "cyan": WD_COLOR_INDEX.TURQUOISE,
                    "pink": WD_COLOR_INDEX.PINK,
                    "blue": WD_COLOR_INDEX.BLUE,
                    "red": WD_COLOR_INDEX.RED,
                    "dark_blue": WD_COLOR_INDEX.DARK_BLUE,
                    "teal": WD_COLOR_INDEX.TEAL,
                    "gray": WD_COLOR_INDEX.GRAY_25,
                    "grey": WD_COLOR_INDEX.GRAY_25,
                }
                hl_value = highlight_map.get(font_config.highlight.lower())
                if hl_value is not None:
                    font.highlight_color = hl_value
            except (ImportError, AttributeError):
                pass

        # East Asian font via XML
        rpr = run._element.find(qn('w:rPr'))
        if rpr is None:
            rpr = sub_element(run._element, 'w:rPr')

        if font_config.cn:
            text_effects_xml.apply_east_asian_font(rpr, font_config.cn)

        # Text effects
        if font_config.effects:
            if font_config.effects.shadow:
                text_effects_xml.apply_shadow(rpr)
            if font_config.effects.outline:
                text_effects_xml.apply_outline(rpr)
            if font_config.effects.emboss:
                text_effects_xml.apply_emboss(rpr)
            if font_config.effects.engrave:
                text_effects_xml.apply_engrave(rpr)

        # Character spacing
        if font_config.spacing is not None:
            text_effects_xml.apply_character_spacing(rpr, font_config.spacing)

        # Small caps / All caps / Hidden / Double strikethrough
        if font_config.small_caps:
            text_effects_xml.apply_small_caps(rpr)
        if font_config.all_caps:
            text_effects_xml.apply_all_caps(rpr)
        if font_config.hidden:
            text_effects_xml.apply_hidden(rpr)
        if font_config.double_strikethrough:
            text_effects_xml.apply_double_strikethrough(rpr)

        # Emphasis mark / Ligatures / RTL
        if font_config.emphasis_mark:
            text_effects_xml.apply_emphasis_mark(rpr, font_config.emphasis_mark)
        if font_config.ligatures:
            text_effects_xml.apply_ligatures(rpr, font_config.ligatures)
        if font_config.rtl:
            text_effects_xml.apply_rtl(rpr)

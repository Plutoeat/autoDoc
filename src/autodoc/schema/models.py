"""Pydantic v2 models for the complete YAML document configuration schema."""

from __future__ import annotations

from typing import Annotated, Any, Literal, Union

from pydantic import BaseModel, ConfigDict, Field


# ---------------------------------------------------------------------------
# Page setup
# ---------------------------------------------------------------------------

class MarginsConfig(BaseModel):
    """Page margin settings (all values in cm)."""
    top: float = 2.54
    bottom: float = 2.54
    left: float = 3.18
    right: float = 3.18
    header_distance: float = 1.5
    footer_distance: float = 1.25


class ColumnsConfig(BaseModel):
    """Multi-column layout settings."""
    count: int = 1
    spacing: float = 1.27
    equal_width: bool = True
    balance: bool = False
    widths: list[float] | None = None
    separator: bool = False


class LineNumberConfig(BaseModel):
    """Line numbering settings."""
    start: int = 1
    count_by: int = 1
    restart: str = "each_page"  # each_page | continuous | each_section


class BorderConfig(BaseModel):
    """Single border definition."""
    style: str = "single"
    width: float = 0.5       # pt
    color: str = "000000"
    spacing: float = 1        # pt


class BorderSetConfig(BaseModel):
    """Set of borders for four sides."""
    top: BorderConfig | None = None
    bottom: BorderConfig | None = None
    left: BorderConfig | None = None
    right: BorderConfig | None = None
    tl_to_br: BorderConfig | None = None  # top-left to bottom-right diagonal
    tr_to_bl: BorderConfig | None = None  # top-right to bottom-left diagonal


class PageConfig(BaseModel):
    """Page size, orientation, margins and related layout settings."""
    size: str = "A4"
    width: float | None = None
    height: float | None = None
    orientation: str = "portrait"
    margins: MarginsConfig = Field(default_factory=MarginsConfig)
    gutter: float = 0
    columns: ColumnsConfig | None = None
    page_borders: BorderSetConfig | None = None
    line_numbers: LineNumberConfig | None = None
    vertical_alignment: str | None = None
    page_number_format: str | None = None  # "arabic" | "roman" | "roman_upper" | "letter" | "letter_upper"
    page_number_start: int | None = None  # Starting page number


# ---------------------------------------------------------------------------
# Style definitions
# ---------------------------------------------------------------------------

class TextEffectsConfig(BaseModel):
    """Font-level visual effects."""
    shadow: bool = False
    outline: bool = False
    emboss: bool = False
    engrave: bool = False


class FontConfig(BaseModel):
    """Font specification with full formatting options."""
    cn: str = "宋体"
    en: str | None = None
    size: str | int | float = "小四"
    bold: bool = False
    italic: bool = False
    underline: str | bool = False
    strikethrough: bool = False
    double_strikethrough: bool = False
    superscript: bool = False
    subscript: bool = False
    color: str = "000000"
    highlight: str | None = None
    spacing: float | None = None
    effects: TextEffectsConfig | None = None
    small_caps: bool = False
    all_caps: bool = False
    hidden: bool = False
    emphasis_mark: str | None = None  # dot/comma/circle/underDot
    ligatures: str | None = None  # none/standard/contextual/all
    rtl: bool = False


class TabStopConfig(BaseModel):
    """Tab stop definition."""
    position: float
    alignment: str = "left"
    leader: str = "none"


class ParagraphBordersConfig(BaseModel):
    """Paragraph-level borders (includes between for adjacent paragraphs)."""
    top: BorderConfig | None = None
    bottom: BorderConfig | None = None
    left: BorderConfig | None = None
    right: BorderConfig | None = None
    between: BorderConfig | None = None


class ParagraphFormatConfig(BaseModel):
    """Paragraph formatting options."""
    alignment: str = "左对齐"
    left_indent: float = 0
    right_indent: float = 0
    first_line_indent: float | bool | str = False
    hanging_indent: float | None = None
    space_before: float = 0
    space_after: float = 0
    line_spacing_rule: str = "单倍行距"
    line_spacing: float | None = None
    keep_with_next: bool = False
    keep_together: bool = False
    page_break_before: bool = False
    widow_orphan_control: bool = True
    outline_level: int | None = None
    borders: ParagraphBordersConfig | None = None
    shading: str | None = None
    tab_stops: list[TabStopConfig] | None = None
    drop_cap: str | None = None  # drop/margin
    drop_cap_lines: int = 3
    suppress_hyphenation: bool = False
    bidi: bool = False


class ListLevelConfig(BaseModel):
    """Definition for one level in a numbered/bulleted list."""
    format: str | None = None       # decimal, lower_alpha, etc.
    text: str | None = None          # e.g. "%1."
    bullet: str | None = None
    indent: float = 0.63             # cm


class ListConfig(BaseModel):
    """List style configuration."""
    list_type: str = "bullet"
    levels: list[ListLevelConfig] = Field(default_factory=list)


class StyleConfig(BaseModel):
    """A complete style definition (paragraph, character, table, etc.)."""
    model_config = ConfigDict(extra="forbid")

    name: str
    method: str = "add"
    base_style: str = "Normal"
    type: str = "paragraph"
    font: FontConfig = Field(default_factory=FontConfig)
    paragraph: ParagraphFormatConfig | None = None
    next_style: str | None = None
    list_config: ListConfig | None = None


# ---------------------------------------------------------------------------
# Content blocks
# ---------------------------------------------------------------------------

class BookmarkConfig(BaseModel):
    """A bookmark (anchor point for cross-references)."""
    name: str  # Unique bookmark name


class CrossRefConfig(BaseModel):
    """Cross-reference to a bookmark."""
    bookmark_name: str  # Target bookmark name
    display_text: str = ""  # What to show (if empty, shows bookmark content)


class RubyConfig(BaseModel):
    """Phonetic guide (拼音/注音) configuration."""
    base_text: str
    ruby_text: str
    ruby_size: float = 0.5  # relative size
    ruby_align: str = "center"  # center/left/right/distribute


class RunConfig(BaseModel):
    """A single text run inside a paragraph."""
    text: str = ""
    font: FontConfig | None = None
    type: str | None = None          # optional, for cross_ref etc.
    bookmark: BookmarkConfig | None = None  # Place a bookmark here
    cross_ref: CrossRefConfig | None = None  # Insert cross-reference
    url: str | None = None  # Make this run a hyperlink
    ruby: RubyConfig | None = None


class CaptionConfig(BaseModel):
    """Caption for images, tables, formulas."""
    text: str = ""
    category: str = "figure"
    position: str = "below"
    style: str | None = None
    chapter_prefix: bool = False
    chapter_level: int = 1
    separator: str = "-"
    format: str | None = None


class ParagraphBlock(BaseModel):
    """A paragraph content block."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["paragraph"] = "paragraph"
    text: str = ""
    style: str = "Normal"
    alignment: str | None = None
    runs: list[RunConfig] | None = None
    override: ParagraphFormatConfig | None = None


class HeadingBlock(BaseModel):
    """A heading content block."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["heading"] = "heading"
    text: str
    level: int
    style: str | None = None


class ImagePositionConfig(BaseModel):
    """Floating image position settings."""
    horizontal: str = "left"
    vertical: str = "top"
    relative_to_h: str = "column"
    relative_to_v: str = "paragraph"
    offset_x: float = 0
    offset_y: float = 0


class ImageCropConfig(BaseModel):
    """Image crop percentages."""
    left: float = 0
    right: float = 0
    top: float = 0
    bottom: float = 0


class ImageBlock(BaseModel):
    """An image content block."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["image"] = "image"
    path: str
    width: float | None = None
    height: float | None = None
    placement: str = "inline"
    wrapping: str | None = None
    position: ImagePositionConfig | None = None
    transparency: float | None = None
    crop: ImageCropConfig | None = None
    rotation: float | None = None
    alt_text: str | None = None
    border: BorderConfig | None = None
    caption: CaptionConfig | None = None
    effects: "ImageEffectsConfig | None" = None


class CellConfig(BaseModel):
    """Individual table cell configuration."""
    row: int
    col: int
    text: str | None = None
    style: str | None = None
    merge_right: int = 0
    merge_down: int = 0
    shading: str | None = None
    vertical_alignment: str = "top"
    text_direction: str = "horizontal"
    borders: BorderSetConfig | None = None


class TableBordersConfig(BaseModel):
    """Table-level border configuration."""
    all: BorderConfig | None = None       # shorthand for all borders
    top: BorderConfig | None = None
    bottom: BorderConfig | None = None
    left: BorderConfig | None = None
    right: BorderConfig | None = None
    insideH: BorderConfig | None = None
    insideV: BorderConfig | None = None


class TableBlock(BaseModel):
    """A table content block."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["table"] = "table"
    rows: int
    cols: int
    style: str | None = None
    col_widths: list[float] | None = None
    row_heights: list[float] | None = None
    alignment: str = "center"
    autofit: str = "fixed"
    repeat_header: bool = False
    borders: TableBordersConfig | None = None
    cells: list[CellConfig] | None = None
    caption: CaptionConfig | None = None


class FormulaBlock(BaseModel):
    """A LaTeX formula content block."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["formula"] = "formula"
    latex: str
    display: str = "inline"
    caption: CaptionConfig | None = None


class ListItemConfig(BaseModel):
    """A single item in a list (supports nesting)."""
    text: str = ""
    level: int = 0
    runs: list[RunConfig] | None = None
    paragraphs: list[ParagraphBlock] | None = None
    items: list[ListItemConfig] | None = None
    restart: bool = False


# Rebuild to resolve the self-referencing type
ListItemConfig.model_rebuild()


class ListBlock(BaseModel):
    """A list content block."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["list"] = "list"
    list_type: str = "bullet"
    style: str | None = None
    items: list[ListItemConfig] = Field(default_factory=list)


class BreakBlock(BaseModel):
    """A break content block (line, page, column)."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["break"] = "break"
    break_type: str      # line, page, column


class SectionBlock(BaseModel):
    """A section break with optional page re-configuration."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["section"] = "section"
    break_type: str = "new_page"
    page: PageConfig | None = None


class TocInsertBlock(BaseModel):
    """Marks the insertion point for a table of contents."""
    model_config = ConfigDict(extra="forbid")

    type: Literal["toc_insert"] = "toc_insert"


class FootnoteBlock(BaseModel):
    """Footnote reference inserted in text."""
    type: Literal["footnote"] = "footnote"
    text: str  # The footnote text content
    style: str | None = None


class EndnoteBlock(BaseModel):
    """Endnote reference inserted in text."""
    type: Literal["endnote"] = "endnote"
    text: str
    style: str | None = None


class HyperlinkBlock(BaseModel):
    """Hyperlink to URL or internal bookmark."""
    type: Literal["hyperlink"] = "hyperlink"
    text: str  # Display text
    url: str | None = None  # External URL
    bookmark: str | None = None  # Internal bookmark name
    style: str | None = None
    font: FontConfig | None = None


class TextBoxBlock(BaseModel):
    """Floating text box."""
    type: Literal["textbox"] = "textbox"
    text: str = ""
    width: float = 5.0  # cm
    height: float = 3.0  # cm
    position: ImagePositionConfig | None = None  # Reuse image positioning
    border: BorderConfig | None = None
    shading: str | None = None  # Background color hex
    font: FontConfig | None = None
    paragraph: ParagraphFormatConfig | None = None


class CommentBlock(BaseModel):
    """Comment/annotation on text."""
    type: Literal["comment"] = "comment"
    text: str  # The text being commented on
    comment: str  # The comment content
    author: str = ""
    date: str | None = None  # ISO format


class PageBackgroundConfig(BaseModel):
    """Page background color or watermark text."""
    color: str | None = None  # Hex background color
    watermark_text: str | None = None
    watermark_font: str = "宋体"
    watermark_color: str = "C0C0C0"
    watermark_rotation: int = -45


class GlowConfig(BaseModel):
    """Glow effect for images."""
    radius: float = 6.0  # pt
    color: str = "FFC000"
    alpha: float = 0.4  # 0-1


class ImageEffectsConfig(BaseModel):
    """Visual effects for images."""
    glow: GlowConfig | None = None
    soft_edge: float | None = None  # radius in pt
    reflection: bool = False


class MailMergeFieldBlock(BaseModel):
    """Mail merge field."""
    type: Literal["mail_merge"] = "mail_merge"
    field_name: str
    display_text: str = ""


class FormFieldBlock(BaseModel):
    """Form field (text input, checkbox, dropdown)."""
    type: Literal["form_field"] = "form_field"
    field_type: str = "text"  # text/checkbox/dropdown
    name: str = ""
    default: str = ""
    options: list[str] = []  # for dropdown


class IndexEntryBlock(BaseModel):
    """Index entry marker."""
    type: Literal["index_entry"] = "index_entry"
    text: str  # visible text
    entry: str  # index entry text
    sub_entry: str | None = None


class IndexInsertBlock(BaseModel):
    """Insert index at current position."""
    type: Literal["index_insert"] = "index_insert"


class ShapeBlock(BaseModel):
    """Basic shape (rectangle, ellipse, arrow, etc.)."""
    type: Literal["shape"] = "shape"
    shape_type: str = "rect"  # rect/roundRect/ellipse/triangle/diamond/arrow/line/star5
    width: float = 5.0  # cm
    height: float = 3.0  # cm
    text: str = ""
    fill_color: str | None = None  # hex
    border: BorderConfig | None = None
    position: ImagePositionConfig | None = None
    font: FontConfig | None = None


class ContentControlBlock(BaseModel):
    """Structured Document Tag (content control)."""
    type: Literal["content_control"] = "content_control"
    sdt_type: str = "plain_text"  # rich_text/plain_text/date/dropdown
    tag: str = ""
    title: str = ""
    text: str = ""
    options: list[str] = []  # for dropdown type
    date_format: str | None = None  # for date type


class RevisionBlock(BaseModel):
    """Track change revision marker."""
    type: Literal["revision"] = "revision"
    revision_type: str = "insert"  # insert/delete
    text: str = ""
    author: str = ""
    date: str | None = None


class BibliographyEntryConfig(BaseModel):
    """A single bibliography source entry."""
    tag: str  # unique identifier
    source_type: str = "Book"  # Book/JournalArticle/ConferenceProceedings/etc
    title: str = ""
    author: str = ""
    year: str = ""
    publisher: str | None = None
    journal: str | None = None
    volume: str | None = None
    pages: str | None = None
    url: str | None = None


class BibliographyInsertBlock(BaseModel):
    """Insert bibliography at current position."""
    type: Literal["bibliography_insert"] = "bibliography_insert"
    entries: list[BibliographyEntryConfig] = []
    style: str | None = None  # paragraph style for entries


# Discriminated union of all content block types
ContentBlock = Annotated[
    Union[
        ParagraphBlock,
        HeadingBlock,
        ImageBlock,
        TableBlock,
        FormulaBlock,
        ListBlock,
        BreakBlock,
        SectionBlock,
        TocInsertBlock,
        FootnoteBlock,
        EndnoteBlock,
        HyperlinkBlock,
        TextBoxBlock,
        CommentBlock,
        MailMergeFieldBlock,
        FormFieldBlock,
        IndexEntryBlock,
        IndexInsertBlock,
        ShapeBlock,
        ContentControlBlock,
        RevisionBlock,
        BibliographyInsertBlock,
    ],
    Field(discriminator="type"),
]


# ---------------------------------------------------------------------------
# Header / Footer
# ---------------------------------------------------------------------------

class HeaderFooterContent(BaseModel):
    """Content for a single header or footer zone."""
    content: list[ContentBlock] = Field(default_factory=list)
    tab_stops: list[TabStopConfig] | None = None


class HeaderFooterConfig(BaseModel):
    """Header or footer specification with per-page variants."""
    default: HeaderFooterContent | None = None
    first_page: HeaderFooterContent | None = None
    odd_page: HeaderFooterContent | None = None
    even_page: HeaderFooterContent | None = None
    distance: float | None = None
    border: BorderConfig | None = None


# ---------------------------------------------------------------------------
# Cover page
# ---------------------------------------------------------------------------

class CoverFieldConfig(BaseModel):
    """A single field row in a cover page field table."""
    label: str
    value: str = ""


class FieldTableConfig(BaseModel):
    """Configuration for a field-table element on the cover page."""
    alignment: str = "center"
    label_width: float = 5.0
    value_width: float = 8.0
    font: FontConfig | None = None
    row_spacing: float = 12
    underline_style: str = "single"
    fields: list[CoverFieldConfig] = Field(default_factory=list)


class CoverElement(BaseModel):
    """A single element on the cover page.

    Uses a ``type`` discriminator with all fields optional so that each
    element type only needs its own subset of attributes.
    """
    type: str                                # text | image | spacer | line | field_table

    # --- type "text" ---
    text: str | None = None
    font: FontConfig | None = None
    alignment: str | None = None
    spacing_before: float | None = None
    spacing_after: float | None = None

    # --- type "image" ---
    path: str | None = None
    width: float | None = None
    height: float | None = None
    # alignment reused from above

    # --- type "spacer" ---
    # height reused from above

    # --- type "line" ---
    # width reused from above
    style: str | None = None
    weight: float | None = None
    color: str | None = None
    # alignment reused from above

    # --- type "field_table" ---
    label_width: float | None = None
    value_width: float | None = None
    row_spacing: float | None = None
    underline_style: str | None = None
    fields: list[CoverFieldConfig] | None = None


class CoverConfig(BaseModel):
    """Cover page configuration."""
    page: PageConfig | None = None
    show_header: bool = False
    show_footer: bool = False
    page_break_after: bool = True
    elements: list[CoverElement] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Table of Contents
# ---------------------------------------------------------------------------

class TocConfig(BaseModel):
    """Table of contents settings."""
    title: str = "目    录"
    title_style: str | None = None
    depth: int = 3
    show_page_numbers: bool = True
    hyperlinks: bool = True
    figure_toc: bool = False  # Generate table of figures
    table_toc: bool = False   # Generate table of tables


# ---------------------------------------------------------------------------
# Document properties
# ---------------------------------------------------------------------------

class DocumentProperties(BaseModel):
    """Core document properties (title, author, etc.)."""
    title: str | None = None
    author: str | None = None
    subject: str | None = None
    keywords: str | None = None
    company: str | None = None
    category: str | None = None
    description: str | None = None


# ---------------------------------------------------------------------------
# Top-level
# ---------------------------------------------------------------------------

class DocumentSpec(BaseModel):
    """Full document specification."""
    model_config = ConfigDict(extra="forbid")

    type: str = "custom"
    page: PageConfig = Field(default_factory=PageConfig)
    styles: list[StyleConfig] = Field(default_factory=list)
    content: list[ContentBlock] = Field(default_factory=list)
    header: HeaderFooterConfig | None = None
    footer: HeaderFooterConfig | None = None
    cover: CoverConfig | None = None
    toc: TocConfig | None = None
    background: PageBackgroundConfig | None = None
    properties: DocumentProperties | None = None
    metadata: dict[str, Any] = Field(default_factory=dict)


class DocumentConfig(BaseModel):
    """Root configuration object parsed from YAML."""
    model_config = ConfigDict(extra="forbid")

    version: str = "1.0"
    document: DocumentSpec


# Rebuild models with forward references
RunConfig.model_rebuild()
ImageBlock.model_rebuild()

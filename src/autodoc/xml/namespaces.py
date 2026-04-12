"""OOXML namespace constants and qualified name helper."""

NSMAP = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'wp14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'v': 'urn:schemas-microsoft-com:vml',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingML',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'o': 'urn:schemas-microsoft-com:office:office',
    'xml': 'http://www.w3.org/XML/1998/namespace',
}

# Reverse mapping for lookup
_NS_REVERSE = {v: k for k, v in NSMAP.items()}


def qn(tag: str) -> str:
    """Convert a namespace-prefixed tag to Clark notation.

    Example: qn('w:body') -> '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body'
    """
    prefix, local = tag.split(':')
    uri = NSMAP[prefix]
    return f'{{{uri}}}{local}'


def nsmap(*prefixes: str) -> dict[str, str]:
    """Get a namespace map for the given prefixes."""
    return {p: NSMAP[p] for p in prefixes}

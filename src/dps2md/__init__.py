"""dps2md — parse WPS Presentation (.dps, OLE2 PPT-binary) files into Markdown.

Quick start:

    from dps2md import parse, to_markdown

    doc = parse("file.dps")
    print(doc.main_text)
    print(to_markdown(doc.slides))
"""
from dps2md.core import (
    DpsDocument,
    DpsParseError,
    Slide,
    parse,
    to_markdown,
)

__all__ = [
    "DpsDocument",
    "DpsParseError",
    "Slide",
    "parse",
    "to_markdown",
]
__version__ = "0.1.0"

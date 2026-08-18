"""Core parser for WPS Presentation (.dps) OLE2 binary files.

A ``.dps`` file is an OLE2 compound document whose ``PowerPoint Document``
stream is a binary MS-PPT-style record tree. Unlike standard ``.ppt``,
WPS Office stores the real slide text in a WPS-specific text atom
(``rt=0x0FA0``, UTF-16LE) nested inside each slide's OfficeArt shape tree,
rather than in the standard ``TextCharsAtom`` (``rt=0x0FBA``).

This library mirrors the design of ``wps2md``: it opens the OLE2 container
with ``olefile``, walks the record tree, recovers the per-slide text runs,
and exposes structured output plus a Markdown renderer. Both ``.dps``
(WPS, slides via ``rt=0x03EE``) and legacy ``.ppt`` (slides via
``rt=0x03F8`` with ``TextCharsAtom`` text) are supported.
"""
from __future__ import annotations

import io
import re
import struct
from dataclasses import dataclass, field
from pathlib import Path
from typing import Union

import olefile  # type: ignore[import-untyped]

# ---------------------------------------------------------------------------
# MS-PPT record types (MS-PPT §2.4) plus the WPS-specific extensions used
# inside .dps files.
# ---------------------------------------------------------------------------
_RT_DOCUMENT = 0x03E8   # 1000 — Document container (internal markers only)
_RT_MASTER = 0x03F8     # 1016 — Master slide (placeholder chrome to skip)
_RT_SLIDE_WPS = 0x03EE  # 1006 — WPS content-slide container
_RT_TEXT_WPS = 0x0FA0   # 4000 — WPS-specific text chars atom (UTF-16LE)
_RT_TEXT_CHARS = 0x0FBA  # 4026 — standard TextCharsAtom (UTF-16LE)
_RT_TEXT_BYTES = 0x0FA8  # 4008 — standard TextBytesAtom (CP1252)

_VER_CONTAINER = 0x0F   # recVer == 0x0F marks a container; otherwise an atom
_REC_HEADER = 8         # U16 verInstance | U16 recType | U32 recLen

_U16 = struct.Struct("<H")
_U32 = struct.Struct("<I")

# Control-char translation for PPT text. In PPT, 0x0D (CR) is the paragraph
# delimiter (split out before cleaning) and 0x0B (VT) is a hard line break.
_TRANS = str.maketrans({
    "\x0b": "\n",   # vertical tab → line break
    "\xa0": " ",    # NBSP → space
})


class DpsParseError(Exception):
    """Raised when the file cannot be parsed as a WPS/.dps presentation."""


@dataclass
class Slide:
    """One slide's text runs in document (z-order) order.

    Each text run corresponds to one shape's text (a textbox / title /
    bullet body). Multi-paragraph shapes are already split on the PPT
    paragraph delimiter (0x0D) into separate runs.
    """

    text_runs: list[str]

    @property
    def text(self) -> str:
        """All runs joined by newlines, blanks removed."""
        return "\n".join(r for r in self.text_runs if r)


@dataclass
class DpsDocument:
    """Parsed .dps / .ppt document."""

    slides: list[Slide] = field(default_factory=list)
    main_text: str = ""
    encoding: str = "utf-16-le"
    num_pages: int | None = None


# ---------------------------------------------------------------------------
# Text cleaning
# ---------------------------------------------------------------------------
def _clean(text: str) -> str:
    if not text:
        return ""
    text = text.translate(_TRANS)
    # drop binary control chars except tab/newline
    text = re.sub(r"[\x00-\x08\x0c\x0e-\x1f\x7f]", "", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _is_master_boilerplate(run: str) -> bool:
    """True for the boilerplate WPS/PowerPoint writes into a master slide:
    the ``Click to edit Master ...`` prompts, the standard level labels
    (``Second level`` .. ``Fifth level``), the theme name, and standalone
    bullet glyphs."""
    r = run.strip()
    if not r:
        return True
    if r in ("*", "·", "Office Theme"):
        return True
    if r.startswith("Click to edit Master"):
        return True
    if r in ("Second level", "Third level", "Fourth level", "Fifth level"):
        return True
    return False


def _slide_is_master(runs: list[str]) -> bool:
    """A slide is the master if any of its runs is master boilerplate."""
    return any(_is_master_boilerplate(r) for r in runs)


# ---------------------------------------------------------------------------
# Record-tree walker
# ---------------------------------------------------------------------------
def _iter_records(data: bytes, start: int, end: int):
    """Yield ``(ver, instance, rec_type, rec_len, body_off, body_end)`` for
    each 8-byte-header record in ``[start, end)``. Stops cleanly on a
    truncated trailing record."""
    off = start
    n = len(data)
    while off + _REC_HEADER <= end:
        if off + 8 > n:
            return
        ver_instance, rec_type, rec_len = struct.unpack_from("<HHI", data, off)
        ver = ver_instance & 0x000F
        instance = ver_instance >> 4
        body = off + _REC_HEADER
        body_end = body + rec_len
        if body_end > end:
            # truncated — stop walking this region
            return
        yield ver, instance, rec_type, rec_len, body, body_end
        off = body_end


def _collect_text(data: bytes, start: int, end: int, out: list[str]) -> None:
    """Recursively collect text from WPS (``0x0FA0``) and standard
    (``0x0FBA``/``0x0FA8``) text atoms anywhere in ``[start, end)``.

    PPT uses 0x0D (CR) as the paragraph delimiter, so each atom is split
    on it into one run per paragraph. Containers (recVer == 0x0F) are
    descended into; atoms are leaves and never recursed."""
    for ver, _instance, rec_type, _rlen, body, body_end in _iter_records(
        data, start, end
    ):
        if rec_type == _RT_TEXT_WPS:
            raw = data[body:body_end]
            text = raw.decode("utf-16-le", errors="replace")
            for para in text.split("\r"):
                out.append(_clean(para))
        elif rec_type == _RT_TEXT_CHARS:
            raw = data[body:body_end]
            text = raw.decode("utf-16-le", errors="replace")
            for para in text.split("\r"):
                out.append(_clean(para))
        elif rec_type == _RT_TEXT_BYTES:
            raw = data[body:body_end]
            text = raw.decode("cp1252", errors="replace")
            for para in text.split("\r"):
                out.append(_clean(para))
        elif ver == _VER_CONTAINER:
            _collect_text(data, body, body_end, out)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------
_SUPPORTED_SUFFIXES = (".dps", ".ppt")


def parse(source: Union[str, Path, bytes, bytearray, memoryview]) -> DpsDocument:
    """Parse a ``.dps`` (or legacy ``.ppt``) file into a :class:`DpsDocument`.

    ``source`` may be a filesystem path (``str`` / :class:`pathlib.Path`) or
    the raw bytes of an OLE2 compound document. Raises :class:`DpsParseError`
    for unsupported extensions, non-OLE2 input, missing ``PowerPoint
    Document`` stream, or unreadable streams.
    """
    if isinstance(source, (bytes, bytearray, memoryview)):
        ole = olefile.OleFileIO(io.BytesIO(bytes(source)))
    else:
        path = Path(source)
        if path.suffix.lower() not in _SUPPORTED_SUFFIXES:
            raise DpsParseError(
                f"Only .dps and .ppt files are supported (got {path.suffix!r})"
            )
        ole = olefile.OleFileIO(str(path))
    try:
        if not ole.exists("PowerPoint Document"):
            raise DpsParseError(
                "No PowerPoint Document stream — not a presentation"
            )
        ppt = ole.openstream("PowerPoint Document").read()
        if len(ppt) < _REC_HEADER:
            raise DpsParseError("PowerPoint Document stream too small")

        slides: list[Slide] = []
        # Pass 1: collect WPS content slides (rt=0x03EE). Top-level records
        # are a flat sequence; walk each container.
        for ver, _inst, rec_type, _rlen, body, body_end in _iter_records(
            ppt, 0, len(ppt)
        ):
            if ver != _VER_CONTAINER or rec_type != _RT_SLIDE_WPS:
                continue
            runs: list[str] = []
            _collect_text(ppt, body, body_end, runs)
            runs = [r for r in runs if r]
            if runs:
                slides.append(Slide(runs))

        # Pass 2 (fallback for legacy .ppt, which has no 0x03EE slides):
        # treat 0x03F8 records as slides, skipping the master entirely.
        if not slides:
            for ver, _inst, rec_type, _rlen, body, body_end in _iter_records(
                ppt, 0, len(ppt)
            ):
                if ver != _VER_CONTAINER or rec_type != _RT_MASTER:
                    continue
                runs = []
                _collect_text(ppt, body, body_end, runs)
                if _slide_is_master(runs):
                    continue
                runs = [r for r in runs if r]
                if runs:
                    slides.append(Slide(runs))

        # num_pages from OLE SummaryInformation if available, else slide count.
        num_pages: int | None
        try:
            meta = ole.get_metadata()
            num_pages = getattr(meta, "num_pages", None)
        except Exception:
            num_pages = None
        if not num_pages:
            num_pages = len(slides) if slides else None

        main = "\n\n".join(s.text for s in slides if s.text)
        return DpsDocument(
            slides=slides,
            main_text=main,
            encoding="utf-16-le",
            num_pages=num_pages,
        )
    finally:
        ole.close()


def to_markdown(slides: list[Slide]) -> str:
    """Render slides to Markdown.

    Each slide becomes an ``## `` section whose heading is the slide's
    first text run (typically the title) and whose body is the remaining
    runs as blank-line-separated paragraphs. Output ends with a single
    trailing newline, mirroring ``wps2md.to_markdown``.
    """
    blocks: list[str] = []
    for slide in slides:
        runs = [r for r in slide.text_runs if r]
        if not runs:
            continue
        title = runs[0]
        body = runs[1:]
        section = [f"## {title}"]
        section.extend(body)
        blocks.append("\n\n".join(section))
    return "\n\n".join(blocks) + "\n" if blocks else ""

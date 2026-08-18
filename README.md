# dps2md

[English](README.md) | [简体中文](README.zh-CN.md)

A tiny Python library and CLI for converting **WPS Presentation `.dps`**
files (OLE2 compound documents carrying a binary MS-PPT-style record tree)
into structured text and Markdown. Legacy **PowerPoint 97-2003 `.ppt`**
files are also supported as a fallback.

`.dps` is the native WPS Office presentation format. Unlike `.pptx`
(OOXML/zip, readable by `python-pptx`), a `.dps` file is a binary OLE2
container whose `PowerPoint Document` stream is a tree of PPT records.

The key quirk this library handles: WPS Office does **not** store slide
text in the standard `TextCharsAtom` (`0x0FBA`) — those atoms only carry
template chrome like `Office Theme`. The real text lives in a
WPS-specific text atom (`0x0FA0`, UTF-16LE) nested inside each slide's
OfficeArt shape tree. `dps2md` walks the record tree, collects those
atoms per slide, skips the master slide's placeholder boilerplate, and
renders the result as Markdown.

This project mirrors the design of [`wps2md`](https://github.com/listeng/wps2md)
(the sibling library for `.wps`/`.doc` Word-binary files).

## Install

```bash
pip install dps2md
```

## CLI

```bash
dps2md example.dps                  # print Markdown to stdout
dps2md example.dps > example.md
dps2md example.ppt                  # legacy .ppt also supported
python -m dps2md example.dps        # equivalent
```

## Library

```python
from dps2md import parse, to_markdown

doc = parse("example.dps")             # path (str or pathlib.Path)
# or pass raw bytes (e.g. from an upload, S3, zip member, etc.)
# doc = parse(open("example.dps", "rb").read())
print(doc.main_text)                   # all slide text, joined
print(doc.num_pages)                   # slide count
print(to_markdown(doc.slides))         # Markdown

for slide in doc.slides:
    print(slide.text_runs)             # list[str], one per shape
    print(slide.text)                  # runs joined by newlines
```

## API

- `parse(source) -> DpsDocument` — parse a `.dps`/`.ppt` file from a path
  (`str` or `pathlib.Path`) or from raw `bytes`.
- `DpsDocument` — dataclass with `slides`, `main_text`, `encoding`,
  `num_pages`.
- `Slide` — dataclass with `text_runs: list[str]` (one entry per shape's
  text, in z-order; multi-paragraph shapes are split on the PPT paragraph
  delimiter `0x0D`). `Slide.text` joins the runs.
- `to_markdown(slides) -> str` — render each slide as an `## ` section
  (heading = first run, body = remaining runs).
- `DpsParseError` — raised for unsupported extensions, non-OLE2 input,
  missing `PowerPoint Document` stream, or unreadable streams.

## How it works

1. Open the OLE2 container with `olefile` and read the
   `PowerPoint Document` stream.
2. Walk the top-level PPT records (8-byte header: `U16 verInstance |
   U16 recType | U32 recLen`; `recVer == 0x0F` marks a container).
3. Each **WPS content slide** is a top-level container of type
   `0x03EE`. For each, recursively descend the OfficeArt shape tree and
   collect every `0x0FA0` (WPS, UTF-16LE) text atom; standard
   `0x0FBA`/`0x0FA8` atoms are also collected for `.ppt` compatibility.
4. Split each text atom on `0x0D` (the PPT paragraph delimiter) into
   separate runs.
5. The master slide (`0x03F8`) and its `Click to edit Master ...`
   placeholder chrome are skipped. For `.ppt` (no `0x03EE` slides), the
   `0x03F8` records are used instead, with the master detected and
   dropped.

## Limitations

- Only text is recovered — images, charts, tables, animations, and
  layout/positioning are not surfaced.
- Slide structure is flat (a list of text runs per slide); the mapping
  of runs to placeholders (title vs. body) is heuristic (first run as
  title) and may not always match the visual layout.
- Encrypted/password-protected files are not supported.

## License

MIT

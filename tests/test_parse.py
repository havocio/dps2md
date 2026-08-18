import pathlib

import pytest

from src.dps2md import DpsParseError, Slide, parse, to_markdown

TESTS_DIR = pathlib.Path(__file__).parent
SAMPLE = TESTS_DIR / "sample.dps"


@pytest.fixture(scope="module")
def doc():
    if not SAMPLE.exists():
        pytest.skip(f"{SAMPLE.name} not present")
    return parse(SAMPLE)


@pytest.fixture(scope="module")
def md(doc):
    return to_markdown(doc.slides)


def test_main_text_nonempty(doc):
    assert len(doc.main_text) > 0


def test_slide_count(doc):
    assert len(doc.slides) == 8


def test_num_pages(doc):
    assert doc.num_pages == 8


def test_first_slide_title(doc):
    assert doc.slides[0].text_runs
    assert doc.slides[0].text_runs[0] == "纵行汽车"


def test_markdown_starts_with_heading(md):
    assert md.startswith("## 纵行汽车")


def test_known_content_present(doc):
    assert "2026年新品发布会" in doc.main_text
    assert "¥529,800" in doc.main_text
    assert "感谢观看" in doc.main_text


def test_last_slide_present(md):
    assert "www.zongxingauto.com" in md


def test_master_chrome_not_leaked(doc):
    assert "Click to edit Master" not in doc.main_text
    assert "Office Theme" not in doc.main_text


def test_slide_text_property(doc):
    s = doc.slides[0]
    assert isinstance(s, Slide)
    assert "纵行汽车" in s.text


def test_markdown_ends_with_single_newline(md):
    assert md.endswith("\n")
    assert not md.endswith("\n\n")


def test_parse_from_bytes_matches_path():
    from_path = to_markdown(parse(SAMPLE).slides)
    from_bytes = to_markdown(parse(SAMPLE.read_bytes()).slides)
    assert from_path == from_bytes


def test_rejects_unsupported_extension(tmp_path):
    p = tmp_path / "foo.txt"
    p.write_bytes(b"\xd0\xcf\x11\xe0")
    with pytest.raises(DpsParseError):
        parse(p)


def test_rejects_non_ole_bytes():
    with pytest.raises(Exception):
        parse(b"not an OLE2 document")

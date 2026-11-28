"""Storyline .story parsing, write-back, and the unpacked-size guard."""
import xml.etree.ElementTree as ET
import zipfile

import pytest
from fixtures import OPTS_EN, OPTS_ES, STEM_EN, STEM_ES

import story_parser as sp

SLIDE = "story/slides/slide1.xml"


def test_get_story_questions(story_path):
    qs = sp.get_story_questions(str(story_path))
    assert len(qs) == 1  # slide2 has no <choices>
    q = qs[0]
    assert q["slide_file"] == SLIDE and q["slide_title"] == "Planets quiz"
    assert q["stem"] == STEM_EN and q["q_type"] == "MCQ" and q["n_correct"] == 1
    assert [o["text"] for o in q["options"]] == OPTS_EN
    assert [o["correct"] for o in q["options"]] == [True, False, False]


def test_apply_story_mappings_writes_new_file(story_path, tmp_path):
    original = story_path.read_bytes()
    pptx_q = {"id": 1, "stem": STEM_ES, "options": OPTS_ES}
    out = tmp_path / "out" / "course.story"
    results = sp.apply_story_mappings(str(story_path), [pptx_q],
                                      [{"story_slide_file": SLIDE, "pptx_id": 1}], str(out))
    assert results == [{"slide_file": SLIDE, "changes": 4}]
    assert story_path.read_bytes() == original  # input never modified

    with zipfile.ZipFile(out) as z:
        assert sorted(z.namelist()) == sorted(zipfile.ZipFile(story_path).namelist())
        assert z.read("story/media/readme.txt") == b"untouched"
        xml = z.read(SLIDE).decode()
    for en, es in zip(OPTS_EN, OPTS_ES):
        assert f"<plain>{es}</plain>" in xml and f"<plain>{en}</plain>" not in xml
        assert f'Span Text="{es}"' in xml
    assert f"<plain>{STEM_ES}</plain>" in xml and f'typeName="{STEM_ES}"' in xml
    # opN labels and correct/incorrect flags are preserved.
    assert all(f'typeName="op{i}"' in xml for i in (1, 2, 3))
    assert xml.count('correct="true"') == 1 and xml.count('correct="false"') == 2

    reparsed = sp.get_story_questions(str(out))[0]
    assert reparsed["stem"] == STEM_ES and [o["text"] for o in reparsed["options"]] == OPTS_ES


def test_apply_story_mappings_reports_missing_pptx(story_path, tmp_path):
    results = sp.apply_story_mappings(str(story_path), [],
                                      [{"story_slide_file": SLIDE, "pptx_id": 5}], str(tmp_path / "o.story"))
    assert results[0]["error"] and results[0]["changes"] == 0


def test_xml_encoding_helpers():
    assert sp._xml_attr_encode('a & "b" <c>\n') == "a &amp; &quot;b&quot; &lt;c&gt; "
    assert sp._xml_text_encode("x < y & z") == "x &lt; y &amp; z"


@pytest.mark.parametrize("fn", ["get", "apply"])
def test_zip_bomb_guard_rejects_oversized_archive(story_path, tmp_path, monkeypatch, fn):
    # Declared unpacked size of the fixture is a few KB; lower the 1 GB cap below it
    # instead of building a real 1 GB archive.
    total = sum(i.file_size for i in zipfile.ZipFile(story_path).infolist())
    monkeypatch.setattr(sp, "MAX_UNPACKED_B", total - 1)
    with pytest.raises(ValueError, match="unreasonable size"):
        if fn == "get":
            sp.get_story_questions(str(story_path))
        else:
            sp.apply_story_mappings(str(story_path), [], [], str(tmp_path / "o.story"))


def test_zip_bomb_guard_allows_at_limit(story_path, monkeypatch):
    total = sum(i.file_size for i in zipfile.ZipFile(story_path).infolist())
    monkeypatch.setattr(sp, "MAX_UNPACKED_B", total)
    assert len(sp.get_story_questions(str(story_path))) == 1


def test_default_limit_is_1_gib():
    assert sp.MAX_UNPACKED_B == 1024 ** 3


@pytest.mark.parametrize("text", [
    "Salt & pepper", "x < 5 > y", 'Say "hello"', "l'eau", "C:\\new\\1 folder",
    "&amp; written literally", "नमस्ते مرحبا",
])
def test_special_characters_keep_rich_text_valid(story_path, tmp_path, text):
    pptx_q = {"id": 1, "stem": f"{text} stem?", "options": [f"{text} {i}" for i in (1, 2, 3)]}
    out = tmp_path / "out.story"
    sp.apply_story_mappings(str(story_path), [pptx_q],
                            [{"story_slide_file": SLIDE, "pptx_id": 1}], str(out))
    root = ET.fromstring(zipfile.ZipFile(out).read(SLIDE))
    spans = []
    for el in root.iter("text"):
        inner = ET.fromstring(el.text)  # raises if the rich text is broken
        spans += [s.get("Text") for s in inner.iter("Span")]
    assert sorted(spans) == sorted([pptx_q["stem"], *pptx_q["options"]])
    assert sorted(p.text for p in root.iter("plain")) == sorted(spans)
    read = sp.get_story_questions(str(out))[0]
    assert read["stem"] == pptx_q["stem"]
    assert [o["text"] for o in read["options"]] == pptx_q["options"]


def test_soft_returns_do_not_break_xml(story_path, tmp_path):
    pptx_q = {"id": 1, "stem": "first\x0bsecond?", "options": ["a\x01b", "two", "three"]}
    out = tmp_path / "out.story"
    sp.apply_story_mappings(str(story_path), [pptx_q],
                            [{"story_slide_file": SLIDE, "pptx_id": 1}], str(out))
    ET.fromstring(zipfile.ZipFile(out).read(SLIDE))


def test_extra_copy_of_an_option_is_translated_too(story_path, tmp_path):
    with zipfile.ZipFile(story_path) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    xml = entries[SLIDE].decode()
    # An untagged shape before the options that repeats option 2.
    extra = (f'<sp g="dddddddd-0000-0000-0000-000000000001" typeName="{OPTS_EN[1]}"><textBox>'
             f'<text>&lt;Document&gt;&lt;Block&gt;&lt;Span Text="{OPTS_EN[1]}"/&gt;&lt;/Block&gt;&lt;/Document&gt;</text>'
             f'<plain>{OPTS_EN[1]}</plain></textBox></sp>')
    entries[SLIDE] = xml.replace("<pic ", extra + "<pic ", 1).encode()
    src = tmp_path / "dup.story"
    with zipfile.ZipFile(src, "w") as z:
        for n, b in entries.items():
            z.writestr(n, b)
    pptx_q = {"id": 1, "stem": STEM_ES, "options": OPTS_ES}
    out = tmp_path / "out.story"
    sp.apply_story_mappings(str(src), [pptx_q],
                            [{"story_slide_file": SLIDE, "pptx_id": 1}], str(out))
    result = zipfile.ZipFile(out).read(SLIDE).decode()
    assert f"<plain>{OPTS_EN[1]}</plain>" not in result
    assert f'Text="{OPTS_EN[1]}"' not in result
    assert result.count(f"<plain>{OPTS_ES[1]}</plain>") == 2
    assert f"<plain>{STEM_ES}</plain>" in result


def test_longer_translations_replace_every_option(story_path, tmp_path):
    pptx_q = {"id": 1, "stem": STEM_ES, "options": [f"{o} " + "muy largo " * 30 + o for o in OPTS_ES]}
    out = tmp_path / "out.story"
    sp.apply_story_mappings(str(story_path), [pptx_q],
                            [{"story_slide_file": SLIDE, "pptx_id": 1}], str(out))
    read = sp.get_story_questions(str(out))[0]
    assert [o["text"] for o in read["options"]] == pptx_q["options"]
    assert read["stem"] == STEM_ES

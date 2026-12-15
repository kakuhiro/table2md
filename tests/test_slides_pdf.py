import shutil
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

from table2md import finder_pdf, slides_pdf
from table2md.slides_pdf import convert_slides

needs_libreoffice = pytest.mark.skipif(
    not Path("/Applications/LibreOffice.app").exists(), reason="LibreOffice がインストールされていない"
)


def make_deck(path, *texts, hidden=(), font=None, note=None):
    deck = Presentation()
    for i, text in enumerate(texts):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        run = box.text_frame.paragraphs[0].add_run()
        run.text, run.font.name = text, font
        if note:
            slide.notes_slide.notes_text_frame.text = note
        if i in hidden:
            slide._element.set("show", "0")
    deck.save(path)
    return path


class FakeDialog:
    def __init__(self, answer="OK"):
        self.answer, self.messages = answer, []

    def __call__(self, message, *buttons):
        self.messages.append(message)
        return self.answer if self.answer in buttons else buttons[-1]


@needs_libreoffice
def test_japanese_text_hidden_slides_and_clean_folder(tmp_path):
    make_deck(tmp_path / "発表 'A' 1.pptx", "腫瘍体積 µg", "非表示", "最後", hidden=[1], font="メイリオ", note="ノート")
    (tmp_path / "~$発表.pptx").write_bytes(b"lock")
    (tmp_path / "data.xlsx").write_bytes(b"x")
    summary = convert_slides([tmp_path])
    assert [p.name for p in summary.written] == ["発表 'A' 1.pdf"] and not summary.failures
    assert sorted(p.name for p in tmp_path.iterdir()) == sorted(["発表 'A' 1.pptx", "発表 'A' 1.pdf", "~$発表.pptx", "data.xlsx"])
    notices = "\n".join(summary.notices)
    assert "非表示のスライド 1 枚" in notices and "メイリオ" in notices
    assert "表示されていない可能性" not in notices
    pdf = summary.written[0].read_bytes()
    assert slides_pdf._missing_characters(frozenset("腫瘍体積最後"), pdf) == set()
    assert slides_pdf._missing_characters(frozenset("非示ノ"), pdf) == set("非示ノ")  # 非表示スライドとノートは入らない


@needs_libreoffice
def test_vanished_japanese_text_is_reported(tmp_path, monkeypatch):
    # macOS のフォントを渡さないと、LibreOffice は日本語を警告なしに空白にする
    monkeypatch.setattr(slides_pdf, "_FONT_FOLDERS", ())
    make_deck(tmp_path / "a.pptx", "腫瘍体積の推移")
    summary = convert_slides([tmp_path / "a.pptx"])
    assert any("表示されていない可能性" in n and "体" in n for n in summary.notices)


@needs_libreoffice
def test_old_ppt_format(tmp_path):
    pptx = make_deck(tmp_path / "a.pptx", "one", "two")
    ppt = tmp_path / "work" / "a.ppt"
    ppt.parent.mkdir()
    command = [slides_pdf._find_libreoffice(), f"-env:UserInstallation={(tmp_path / 'p').as_uri()}", "--headless"]
    slides_pdf.subprocess.run([*command, "--convert-to", "ppt", "--outdir", ppt.parent, pptx], capture_output=True)
    shutil.copy(pptx, ppt.parent / "a.pptx")
    summary = convert_slides([ppt.parent])
    assert sorted(p.name for p in summary.written) == ["a.pdf", "a_pptx.pdf"] and not summary.failures


@needs_libreoffice
def test_wrong_page_count_leaves_no_pdf(tmp_path, monkeypatch):
    make_deck(tmp_path / "a.pptx", "one", "two")
    monkeypatch.setattr(slides_pdf, "_osascript", lambda script, *args: "1")
    summary = convert_slides([tmp_path])
    assert "スライド 2 枚に対し 1 ページ" in summary.failures[0]
    assert [p.name for p in tmp_path.iterdir()] == ["a.pptx"]


def test_unreadable_files_are_reported(tmp_path, monkeypatch):
    (tmp_path / "locked.pptx").write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 100)
    (tmp_path / "broken.pptx").write_bytes(b"x")
    (tmp_path / "memo.txt").write_text("x")
    make_deck(tmp_path / "hidden.pptx", "a", hidden=[0])
    summary = convert_slides([tmp_path, tmp_path / "memo.txt"])
    failures = "\n".join(summary.failures)
    assert len(summary.failures) == 4 and not summary.written
    for expected in ("locked.pptx: パスワード", "broken.pptx: PowerPoint のファイルとして", "memo.txt: PowerPoint", "表示するスライドが"):
        assert expected in failures
    monkeypatch.setattr(Path, "exists", lambda self: False)
    with pytest.raises(slides_pdf.ConversionError, match="LibreOffice が必要"):
        slides_pdf._find_libreoffice()


@needs_libreoffice
@pytest.mark.parametrize("answer", ["上書き", "そのまま残す"])
def test_finder_asks_before_replacing_a_pdf(tmp_path, answer):
    make_deck(tmp_path / "a.pptx", "one")
    (tmp_path / "a.pdf").write_bytes(b"original")
    dialog = FakeDialog(answer)
    finder_pdf.run([tmp_path / "a.pptx"], dialog)
    assert "a.pdf" in dialog.messages[0] and len(dialog.messages) == 2
    assert ((tmp_path / "a.pdf").read_bytes() == b"original") == (answer == "そのまま残す")


def test_finder_reports_when_nothing_to_convert(tmp_path):
    dialog = FakeDialog()
    finder_pdf.run([tmp_path], dialog)
    assert "ありませんでした" in dialog.messages[0]

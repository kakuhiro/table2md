import openpyxl
import pytest

from table2md import finder_merge
from table2md.convert import convert
from table2md.finder import OPTIONS


class FakeDialog:
    def __init__(self, answer="OK"):
        self.answer, self.messages = answer, []

    def __call__(self, message, *buttons):
        self.messages.append(message)
        return self.answer if self.answer in buttons else buttons[-1]


@pytest.fixture
def study(tmp_path):
    folder = tmp_path / "My report"
    folder.mkdir()
    book = openpyxl.Workbook()
    book.active.title = "体重"
    book.active.append(["ID", "g"])
    book.active.append(["001", 20.5])
    book.create_sheet("腫瘍").append(["x", "a|b"])
    book.save(folder / "data 10.xlsx")
    (folder / "data 2.csv").write_text("k,v\nre,[^1]\n", "utf-8")
    (folder / "メモ.md").write_text("手書きの**メモ**", "utf-8")
    return folder


def merged(folder, name=None):
    return (folder / (name or f"{folder.name}_まとめ.md")).read_text("utf-8")


def test_merges_a_folder_in_natural_order(study):
    dialog = FakeDialog()
    finder_merge.run([study], dialog)
    assert merged(study) == (
        "# まとめ: 3 ファイル\n\n1. data 2.csv\n2. data 10.xlsx（2 つの表）\n3. メモ.md\n"
        "\n---\n\n# 元ファイル: data 2.csv\n\n| k | v |\n| --- | --- |\n| re | [^1] |\n"
        "\n---\n\n# 元ファイル: data 10.xlsx\n\n## シート: 体重\n\n| ID | g |\n| --- | ---: |\n| 001 | 20.5 |\n"
        "\n## シート: 腫瘍\n\n| x | a\\|b |\n| --- | --- |\n"
        "\n---\n\n# 元ファイル: メモ.md\n\n手書きの**メモ**\n"
    )
    assert "3 件のファイル" in dialog.messages[0] and "トークン" in dialog.messages[0]
    assert sorted(p.name for p in study.iterdir()) == ["My report_まとめ.md", "data 10.xlsx", "data 2.csv", "メモ.md"]


def test_already_converted_and_merged_files_are_not_doubled(study):
    convert([study], None, OPTIONS)
    finder_merge.run([study], FakeDialog())
    first = merged(study)
    dialog = FakeDialog("上書き")
    finder_merge.run([study], dialog)
    assert merged(study) == first
    assert first.count("001") == 1 and first.startswith("# まとめ: 3 ファイル")
    assert "変換済みの .md 3 件" in dialog.messages[-1] and "以前まとめた .md 1 件" in dialog.messages[-1]


def test_converted_files_can_be_merged_on_their_own(study):
    written = convert([study], None, OPTIONS).written
    finder_merge.run([p for p in written if "data 10" in p.name], FakeDialog())
    text = merged(study)
    assert text.startswith("# まとめ: 2 ファイル") and "20.5" in text and "a\\|b" in text


@pytest.mark.parametrize("answer, names", [("やめる", {""}), ("上書き", {""}), ("別の名前で保存", {"", "_2"})])
def test_existing_merge_is_not_replaced_without_asking(study, answer, names):
    target = study / "My report_まとめ.md"
    target.write_text("前回", "utf-8")
    dialog = FakeDialog(answer)
    finder_merge.run([study / "data 2.csv"], dialog)
    assert {p.name for p in study.glob("*まとめ*")} == {f"My report_まとめ{n}.md" for n in names}
    assert (target.read_text("utf-8") == "前回") == (answer != "上書き")
    assert len(dialog.messages) == (1 if answer == "やめる" else 2)


def test_footnote_numbers_do_not_collide(tmp_path):
    for name in ("a.md", "b.md"):
        (tmp_path / name).write_text(f"{name}[^1]\n\n[^1]: 脚注\n", "utf-8")
    finder_merge.run([tmp_path], FakeDialog())
    text = merged(tmp_path)
    assert "a.md[^1-1]" in text and "[^1-1]: 脚注" in text and "b.md[^2-1]" in text and "[^2-1]: 脚注" in text


def test_failures_and_same_names_are_shown(tmp_path):
    for folder in ("A", "B"):
        (tmp_path / folder / "sub").mkdir(parents=True)
        (tmp_path / folder / "x.csv").write_text(folder, "utf-8")
    (tmp_path / "A" / "broken.pdf").write_bytes(b"x")
    (tmp_path / "A" / "old.doc").write_bytes(b"x")
    dialog = FakeDialog()
    finder_merge.run([tmp_path / "A", tmp_path / "B"], dialog)
    text = merged(tmp_path)
    assert "# 元ファイル: A/x.csv" in text and "# 元ファイル: B/x.csv" in text
    assert "> 注意: 読み取れず、含まれていません: broken.pdf" in text
    for expected in ("broken.pdf", "old.doc", "中のフォルダは"):
        assert expected in dialog.messages[0]


def test_nothing_to_merge_writes_nothing(tmp_path):
    dialog = FakeDialog()
    finder_merge.run([tmp_path], dialog)
    assert "ありませんでした" in dialog.messages[0] and not list(tmp_path.iterdir())

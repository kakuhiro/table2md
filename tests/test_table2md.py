import csv
import datetime as dt
import io
import random
import re
import socket
import zipfile
from html.parser import HTMLParser

import openpyxl
import pytest
from markdown_it import MarkdownIt
from openpyxl.chart import BarChart, Reference

from table2md import convert as convert_module
from table2md import finder
from table2md.__main__ import main
from table2md.base import Reader, Table
from table2md.markdown import escape_text


@pytest.fixture(autouse=True)
def no_network(monkeypatch):
    def refuse(*args, **kwargs):
        raise AssertionError("通信しようとした")

    monkeypatch.setattr(socket, "socket", refuse)
    monkeypatch.setattr(socket, "getaddrinfo", refuse)


# --- 検証用: 出力を独立した GFM パーサーで表示し、セルの文字列に戻す -------------


class _Cells(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows, self._cell = [], None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.rows.append([])
        elif tag in ("td", "th"):
            self._cell = ""
        elif self._cell is not None:
            self._cell += "\n" if tag == "br" else f"<{tag}>"  # 余計な装飾は不一致として残す

    def handle_endtag(self, tag):
        if tag in ("td", "th"):
            self.rows[-1].append(self._cell)
            self._cell = None

    def handle_data(self, data):
        if self._cell is not None:
            self._cell += data


def rendered(markdown: str) -> list[list[str]]:
    parser = _Cells()
    parser.feed(MarkdownIt("commonmark", {"html": True}).enable(["table", "strikethrough"]).render(markdown))
    return parser.rows


def table_lines(path) -> list[str]:
    return [line for line in path.read_text("utf-8").split("\n") if line.startswith("|")]


def run(folder, *args) -> int:
    return main([str(folder), "-o", str(folder / "out"), *args])


# --- エスケープ -----------------------------------------------------------------


@pytest.mark.parametrize(
    "text, expected",
    [
        ("a|b", r"a\|b"),
        ("a\nb\r\nc\rd", "a<br>b<br>c<br>d"),
        ("<br>", r"\<br>"),  # 元からある <br> という文字は、改行と区別できる
        ("a\\", "a\\\\"),
        # 記法にならないものには触れない
        ("p<0.05", "p<0.05"),
        ("***", "***"),
        ("5*3", "5*3"),
        ("gene_name_1", "gene_name_1"),
        (r"C:\data\x", r"C:\data\x"),
        ("R&D [1]", "R&D [1]"),
    ],
)
def test_escape_examples(text, expected):
    assert escape_text(text) == expected


def test_escape_survives_random_text():
    pieces = list("ab1 |\\`*_~<>[]()&;#!-.\n薬µ") + ["\r\n", "<br>", "&amp;", "](", "**", "__", "~~", "<b>", "\\|", "http://x.y"]
    rng = random.Random(0)
    squash = lambda s: re.sub(r"[ \n]*\n[ \n]*|[ ]+", lambda m: "\n" if "\n" in m[0] else " ", s).strip()
    for _ in range(20_000):
        text = "".join(rng.choices(pieces, k=rng.randint(1, 9)))
        escaped = escape_text(text)
        assert "\n" not in escaped and "\r" not in escaped
        rows = rendered(f"| h | i |\n| --- | --- |\n| {escaped} | end |\n")
        want = squash(text.replace("\r\n", "\n"))
        assert len(rows[1]) == 2 and (squash(rows[1][0]), rows[1][1]) == (want, "end"), (text, escaped)


# --- Excel ----------------------------------------------------------------------


def test_excel_all_sheets_order_types_and_blanks(tmp_path, caplog):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in [
        ["ID", "値", "メモ", "日付", "判定"],
        ["003", 10, "a|b", dt.datetime(2024, 1, 2), True],
        ["001", 0.125, None, dt.datetime(2024, 1, 2, 3, 4, 5), False],
        [None] * 5,
        ["002", -1.5e-7, "1行目\n2行目", None, "NA"],
    ]:
        ws.append(row)
    ws["D2"].number_format = "yyyy/m/d"
    ws["Z99"].font = openpyxl.styles.Font(bold=True)  # 書式だけの空セルは表を広げない
    second = wb.create_sheet("Sheet2")
    second["C3"] = "左上が空"
    hidden = wb.create_sheet("隠し")
    hidden.sheet_state = "hidden"
    hidden["A1"] = "x"
    wb.create_sheet("空")
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=3))
    wb.create_chartsheet("グラフ").add_chart(chart)
    wb.save(tmp_path / "Experiment_A.xlsx")

    assert run(tmp_path) == 0
    out = tmp_path / "out"
    assert sorted(p.name for p in out.iterdir()) == sorted(
        f"Experiment_A_{s}.md" for s in ("Sheet1", "Sheet2", "隠し", "空")
    )
    assert (out / "Experiment_A_Sheet1.md").read_text("utf-8") == (
        "# 元ファイル: Experiment_A.xlsx\n\n"
        "## シート: Sheet1\n\n"
        "| ID | 値 | メモ | 日付 | 判定 |\n"
        "| --- | ---: | --- | --- | --- |\n"
        "| 003 | 10 | a\\|b | 2024-01-02 | TRUE |\n"
        "| 001 | 0.125 |  | 2024-01-02 03:04:05 | FALSE |\n"
        "|  |  |  |  |  |\n"
        "| 002 | -1.5e-07 | 1行目<br>2行目 |  | NA |\n"
    )
    assert rendered((out / "Experiment_A_Sheet2.md").read_text("utf-8")) == [["", "", ""], ["", "", ""], ["", "", "左上が空"]]
    assert "非表示" in (out / "Experiment_A_隠し.md").read_text("utf-8")
    assert "（データなし）" in (out / "Experiment_A_空.md").read_text("utf-8")
    assert "グラフシート" in caplog.text


def _patched_workbook(path, rows_xml: str, number_format_id: int | None = None, merges=()):
    """Excel や測定ソフトは書くが openpyxl では作れない XML を直接埋め込む。"""
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active["A1"].number_format = "0.00"
    buffer = io.BytesIO()
    wb.save(buffer)
    with zipfile.ZipFile(buffer) as src, zipfile.ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name).decode("utf-8")
            if name == "xl/worksheets/sheet1.xml":
                data = re.sub(r"<sheetData>.*</sheetData>", lambda _: f"<sheetData>{rows_xml}</sheetData>", data, flags=re.S)
                if merges:
                    refs = "".join(f'<mergeCell ref="{ref}"/>' for ref in merges)
                    data = data.replace("</sheetData>", f"</sheetData><mergeCells>{refs}</mergeCells>")
                data = re.sub(r'<dimension ref="[^"]*"', '<dimension ref="A1"', data)
            if name == "xl/styles.xml" and number_format_id:
                data = data.replace('numFmtId="2"', f'numFmtId="{number_format_id}"')
            dst.writestr(name, data)


def test_excel_wrong_dimension_does_not_truncate(tmp_path):
    rows = "".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="C{r}"><v>{r * 2}</v></c></row>' for r in (1, 2, 5))
    _patched_workbook(tmp_path / "a.xlsx", rows)
    assert run(tmp_path) == 0
    got = rendered((tmp_path / "out" / "a_Sheet.md").read_text("utf-8"))
    assert got == [["1", "", "2"], ["2", "", "4"], ["", "", ""], ["", "", ""], ["5", "", "10"]]


def test_excel_numbers_are_not_rounded(tmp_path):
    values = ["0.30000000000000004", "123456789012345680", "1.0000000000000002E-8", "100"]
    cells = "".join(f'<c r="{c}1"><v>{v}</v></c>' for c, v in zip("ABCD", values))
    _patched_workbook(tmp_path / "a.xlsx", f'<row r="1">{cells}</row>')
    assert run(tmp_path) == 0
    expected = "| 0.30000000000000004 | 123456789012345680 | 1.0000000000000002e-08 | 100 |"
    assert table_lines(tmp_path / "out" / "a_Sheet.md")[0] == expected


def test_excel_formulas(tmp_path, caplog):
    _patched_workbook(
        tmp_path / "a.xlsx",
        '<row r="1"><c r="A1"><f>1+2</f><v>3</v></c>'  # 計算済み
        '<c r="B1" t="str"><f>IF(1,"","")</f><v></v></c>'  # 結果が空文字列
        '<c r="C1"><f>A1*2</f></c>'  # 結果が未保存
        '<c r="D1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>',
    )
    assert run(tmp_path) == 0
    text = (tmp_path / "out" / "a_Sheet.md").read_text("utf-8")
    assert rendered(text) == [["3", "", "=A1*2", "#DIV/0!"]]
    assert "1 セル" in text and "C1" in text
    assert "数式" in caplog.text


def test_excel_carriage_return_and_furigana(tmp_path):
    _patched_workbook(
        tmp_path / "a.xlsx",
        '<row r="1"><c r="A1" t="inlineStr"><is><t>a_x000D_\nb</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></is></c></row>',
    )
    assert run(tmp_path) == 0
    assert table_lines(tmp_path / "out" / "a_Sheet.md")[0] == "| a<br>b | 東京 |"


def test_excel_japanese_builtin_date_format(tmp_path):
    _patched_workbook(tmp_path / "a.xlsx", '<row r="1"><c r="A1" s="1"><v>45293</v></c></row>', number_format_id=31)
    assert run(tmp_path) == 0
    assert table_lines(tmp_path / "out" / "a_Sheet.md")[0] == "| 2024-01-02 |"


def test_excel_number_unusable_as_date_is_reported(tmp_path):
    _patched_workbook(tmp_path / "a.xlsx", '<row r="1"><c r="A1" s="1"><v>99999999</v></c></row>', number_format_id=14)
    assert run(tmp_path) == 0
    assert "日付として扱えない" in (tmp_path / "out" / "a_Sheet.md").read_text("utf-8")


def _merged_workbook(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in [
        ["表題", None, None, None],
        ["群", "個体", "体重", "備考"],
        ["対照", 1, 20.5, None],
        [None, 2, 21.5, None],
        ["投与", 3, None, "a|b"],
        [None, 4, 19.5, None],
        [None, 5, 18.5, None],
    ]:
        ws.append(row)
    # D3:D4 は左上が空なので、埋める値がない
    for ref in ("A1:XFD1", "A3:A4", "A5:A3000", "D3:D4", "D5:E6"):
        ws.merge_cells(ref)
    wb.save(path)


def test_merged_cells_are_blank_by_default(tmp_path):
    _merged_workbook(tmp_path / "a.xlsx")
    assert run(tmp_path) == 0
    text = (tmp_path / "out" / "a_Sheet.md").read_text("utf-8")
    assert rendered(text)[3] == ["", "2", "21.5", ""] and "注意" not in text


def test_fill_merged_stays_inside_the_table(tmp_path):
    _merged_workbook(tmp_path / "a.xlsx")
    assert run(tmp_path, "--fill-merged") == 0
    text = (tmp_path / "out" / "a_Sheet.md").read_text("utf-8")
    assert rendered(text) == [
        ["表題", "表題", "表題", "表題"],
        ["群", "個体", "体重", "備考"],
        ["対照", "1", "20.5", ""],
        ["対照", "2", "21.5", ""],
        ["投与", "3", "", "a|b"],  # 結合していない空セルは空のまま
        ["投与", "4", "19.5", "a|b"],
        ["投与", "5", "18.5", ""],
    ]
    assert "元は空の 7 セル" in text


def test_fill_merged_keeps_values_hidden_under_a_merge(tmp_path):
    cells = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="B2"><v>9</v></c></row>'
    _patched_workbook(tmp_path / "a.xlsx", cells, merges=["A1:B2"])
    assert run(tmp_path, "--fill-merged") == 0
    got = rendered((tmp_path / "out" / "a_Sheet.md").read_text("utf-8"))
    assert got == [["1", "2"], ["1", "9"]]


# --- CSV ------------------------------------------------------------------------


@pytest.mark.parametrize(
    "encoding, text",
    [
        ("utf-8", "名前,値\n田中,1"),
        ("utf-8-sig", "名前,値\n田中,1"),
        ("utf-16", "名前,値\n田中,1"),
        ("cp932", "①髙橋,値\nｱｲｳ,ソ表"),
        ("cp932", "ｻﾝﾌﾟﾙ,ｱﾀｲ\n1,2"),
        ("euc_jp", "名前,値\nサンプル,あ"),
        ("iso2022_jp", "名前,値\n田中,1"),
        ("cp1252", "conc (µg/mL),temp (°C)\n±1,m²"),
    ],
)
def test_csv_encoding_detection(tmp_path, encoding, text):
    (tmp_path / "a.csv").write_bytes(text.encode(encoding))
    assert run(tmp_path) == 0
    assert rendered((tmp_path / "out" / "a.md").read_text("utf-8")) == [line.split(",") for line in text.split("\n")]


def test_csv_detection_reads_past_the_first_chunk(tmp_path):
    (tmp_path / "a.csv").write_bytes(b"abc,1\n" * 400_000 + "終端,1\n".encode("cp932"))
    assert run(tmp_path) == 0
    assert table_lines(tmp_path / "out" / "a.md")[-1] == "| 終端 | 1 |"


def test_csv_undetectable_encoding_fails_until_specified(tmp_path, caplog):
    (tmp_path / "a.csv").write_bytes("André,1\n".encode("cp1252"))
    assert run(tmp_path) == 1
    assert "--encoding" in caplog.text
    assert run(tmp_path, "--encoding", "cp1252") == 0
    assert table_lines(tmp_path / "out" / "a.md")[0] == "| André | 1 |"


def test_csv_shift_jis_option_accepts_windows_characters(tmp_path):
    (tmp_path / "a.csv").write_bytes("①,髙\n".encode("cp932"))
    assert run(tmp_path, "--encoding", "shift_jis") == 0
    assert table_lines(tmp_path / "out" / "a.md")[0] == "| ① | 髙 |"


def test_csv_keeps_text_verbatim_and_ragged_rows(tmp_path):
    (tmp_path / "a.csv").write_text('装置,X\n\nID,値,備考,追加\n0012,1.50,NA,\n1e5,"1,000","a|b\nc",null\n\n', "utf-8")
    assert run(tmp_path) == 0
    assert table_lines(tmp_path / "out" / "a.md") == [
        "| 装置 | X |  |  |",
        "| --- | --- | --- | --- |",
        "|  |  |  |  |",
        "| ID | 値 | 備考 | 追加 |",
        "| 0012 | 1.50 | NA |  |",
        "| 1e5 | 1,000 | a\\|b<br>c | null |",
    ]


def test_csv_matches_standard_parser_on_random_input(tmp_path):
    rng = random.Random(1)
    path = tmp_path / "a.csv"
    compared = 0
    for _ in range(1_500):
        text = "".join(rng.choices(["a", "1", ",", ",", "\n", "\r\n", '"', '""', '"x"', " ", "'"], k=rng.randint(1, 25)))
        path.write_text(text, "utf-8", newline="")
        table = next(convert_module.CsvReader().tables(path, convert_module.ReadOptions()))
        try:
            got = [list(row) for row in table.rows()]
        except Exception:
            continue  # 引用符が閉じていないなど。欠落させずエラーにできていればよい
        want = list(csv.reader(io.StringIO(text, newline="")))
        trim = lambda rows: [re.sub("\x1f+$", "", "\x1f".join(row)) for row in rows]
        strip_end = lambda rows: rows[: max((i + 1 for i, r in enumerate(rows) if r), default=0)]
        assert strip_end(trim(got)) == strip_end(trim(want)), repr(text)
        compared += 1
    assert compared > 500


def test_csv_unclosed_quote_is_an_error(tmp_path):
    (tmp_path / "a.csv").write_text('a,b\n"x,1\n2,3\n', "utf-8")
    assert run(tmp_path) == 1
    assert not (tmp_path / "out" / "a.md").exists()


def test_csv_other_delimiter(tmp_path, caplog):
    (tmp_path / "a.csv").write_text("a;b\n1,5;2\n", "utf-8")
    (tmp_path / "b.csv").write_text("a\tb\n1\t2\n", "utf-8")
    assert run(tmp_path) == 0
    assert all(any(name in m and "区切り文字" in m for m in caplog.messages) for name in ("a.csv", "b.csv"))
    assert run(tmp_path, "--delimiter", ";", "--overwrite") == 0
    assert table_lines(tmp_path / "out" / "a.md")[-1] == "| 1,5 | 2 |"


# --- フォルダ全体 ---------------------------------------------------------------


@pytest.mark.parametrize("wrap", ["{}", "'{}'", "'{}' ", '"{}"', "escaped"])
def test_path_pasted_with_extra_quotes(tmp_path, wrap):
    folder = tmp_path / "5-Sales data"
    folder.mkdir()
    (folder / "a.csv").write_text("1", "utf-8")
    text = str(folder).replace(" ", "\\ ") if wrap == "escaped" else wrap.format(folder)
    assert main([text]) == 0
    assert (folder / "a.md").exists()


def test_output_goes_next_to_the_source_by_default(tmp_path):
    (tmp_path / "a.csv").write_text("1", "utf-8")
    (tmp_path / "memo.md").write_text("手書きのメモ", "utf-8")
    assert main([str(tmp_path)]) == 0
    assert sorted(p.name for p in tmp_path.iterdir()) == ["a.csv", "a.md", "memo.md"]
    assert (tmp_path / "a.csv").read_text("utf-8") == "1"
    assert (tmp_path / "memo.md").read_text("utf-8") == "手書きのメモ"
    (tmp_path / "a.md").unlink()
    assert main([str(tmp_path / "a.csv")]) == 0  # ファイルを直接指定しても同じ場所
    assert (tmp_path / "a.md").exists()


def test_header_letters(tmp_path):
    (tmp_path / "a.csv").write_text("1,2\n3,4\n", "utf-8")
    assert run(tmp_path, "--header", "letters") == 0
    assert table_lines(tmp_path / "out" / "a.md") == ["| A | B |", "| --- | --- |", "| 1 | 2 |", "| 3 | 4 |"]


def test_same_output_name_never_loses_a_table(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "B"
    for name in ("A.xlsx", "A.xlsm"):
        wb.active["A1"] = name
        wb.save(tmp_path / name)
    (tmp_path / "A_B.csv").write_text("csv", "utf-8")
    assert run(tmp_path) == 0
    contents = {p.name: table_lines(p)[0] for p in (tmp_path / "out").iterdir()}
    assert contents == {"A_B.md": "| A.xlsm |", "A_xlsx_B.md": "| A.xlsx |", "A_B_csv.md": "| csv |"}


def test_existing_output_is_kept_unless_overwrite(tmp_path):
    (tmp_path / "a.csv").write_text("new", "utf-8")
    (tmp_path / "out").mkdir()
    (tmp_path / "out" / "a.md").write_text("手書きのメモ", "utf-8")
    assert run(tmp_path) == 1
    assert (tmp_path / "out" / "a.md").read_text("utf-8") == "手書きのメモ"
    assert run(tmp_path, "--overwrite") == 0
    assert table_lines(tmp_path / "out" / "a.md")[0] == "| new |"


def test_bad_files_do_not_stop_the_rest(tmp_path, caplog):
    (tmp_path / "a_protected.xlsx").write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 100)
    (tmp_path / "b_broken.xlsx").write_bytes(b"not a zip")
    (tmp_path / "~$lock.xlsx").write_bytes(b"x")
    (tmp_path / "old.xls").write_bytes(b"x")
    (tmp_path / "Z.CSV").write_text("ok", "utf-8")
    assert run(tmp_path) == 1
    err = caplog.text
    assert "パスワード" in err and "b_broken.xlsx" in err and "変換しません: old.xls" in err and "~$lock" not in err
    assert [p.name for p in (tmp_path / "out").iterdir()] == ["Z.md"]


def test_new_format_needs_only_a_reader(tmp_path, monkeypatch):
    class XmlTable(Table):
        def rows(self):
            yield ["x", "y"]
            yield [1, 2.5]

    class XmlReader(Reader):
        suffixes = (".demo",)

        def tables(self, path, options):
            yield XmlTable("Data 1")

    monkeypatch.setattr(convert_module, "READERS", [*convert_module.READERS, XmlReader()])
    (tmp_path / "fig.demo").write_text("<x/>", "utf-8")
    assert run(tmp_path) == 0
    assert table_lines(tmp_path / "out" / "fig_Data 1.md") == ["| x | y |", "| ---: | ---: |", "| 1 | 2.5 |"]


def test_final_message_states_the_outcome(tmp_path, caplog):
    caplog.set_level("INFO")
    run(tmp_path)
    assert "ありませんでした" in caplog.messages[-1]
    (tmp_path / "a.csv").write_text("1", "utf-8")
    run(tmp_path)
    assert caplog.messages[-2] == "成功: 1 件すべてを変換しました"
    run(tmp_path)  # 2 回目は出力先が既にあるので失敗する
    assert caplog.messages[-1].startswith("1 件は変換できませんでした")


# --- Finder の右クリック --------------------------------------------------------


class FakeDialog:
    def __init__(self, answer="OK"):
        self.answer, self.messages = answer, []

    def __call__(self, message, *buttons):
        self.messages.append(message)
        return self.answer if self.answer in buttons else buttons[-1]


def test_finder_converts_selected_files_and_folders(tmp_path):
    (tmp_path / "folder").mkdir()
    (tmp_path / "folder" / "b.csv").write_text("1", "utf-8")
    (tmp_path / "a.csv").write_text("1", "utf-8")
    (tmp_path / "not_selected.csv").write_text("1", "utf-8")
    (tmp_path / "memo.txt").write_bytes(b"x")
    (tmp_path / "folder" / "old.xls").write_bytes(b"x")
    dialog = FakeDialog()
    finder.run([tmp_path / "folder", tmp_path / "a.csv", tmp_path / "memo.txt"], dialog)
    assert sorted(str(p.relative_to(tmp_path)) for p in tmp_path.rglob("*.md")) == ["a.md", "folder/b.md"]
    assert len(dialog.messages) == 1
    assert "2 件の .md" in dialog.messages[0] and "トークン" in dialog.messages[0] and "memo.txt: 未対応" in dialog.messages[0]
    assert "変換していないもの:\n・old.xls" in dialog.messages[0]


@pytest.mark.parametrize("answer, content", [("上書き", "| new |"), ("そのまま残す", "| old |")])
def test_finder_asks_before_overwriting(tmp_path, answer, content):
    source = tmp_path / "a.csv"
    source.write_text("old", "utf-8")
    finder.run([source], FakeDialog())
    source.write_text("new", "utf-8")
    dialog = FakeDialog(answer)
    finder.run([source], dialog)
    assert "a.md" in dialog.messages[0] and len(dialog.messages) == 2
    assert table_lines(tmp_path / "a.md")[0] == content


def test_finder_selection_with_same_stem_keeps_both(tmp_path):
    wb = openpyxl.Workbook()
    for name in ("A.xlsx", "A.xlsm"):
        wb.active["A1"] = name
        wb.save(tmp_path / name)
    finder.run([tmp_path / "A.xlsx", tmp_path / "A.xlsm"], FakeDialog())
    contents = {p.name: table_lines(p)[0] for p in tmp_path.glob("*.md")}
    assert contents == {"A_Sheet.md": "| A.xlsx |", "A_xlsm_Sheet.md": "| A.xlsm |"}


def test_finder_reports_when_nothing_to_convert_or_unreadable(tmp_path, monkeypatch):
    dialog = FakeDialog()
    finder.run([tmp_path], dialog)

    def refuse(*args):
        raise PermissionError("Operation not permitted")

    monkeypatch.setattr(finder, "convert", refuse)
    finder.run([tmp_path], dialog)
    assert "ありませんでした" in dialog.messages[0]
    assert "プライバシー" in dialog.messages[1]

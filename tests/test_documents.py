import re

import pymupdf
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import BaseDocTemplate, Frame, FrameBreak, PageBreak, PageTemplate, Paragraph, Table, TableStyle

from table2md.__main__ import main
from table2md.convert import convert, estimate_tokens

STYLES = getSampleStyleSheet()


def to_markdown(path, *args) -> str:
    assert main([str(path), "--overwrite", *args]) == 0
    return path.with_suffix(".md").read_text("utf-8")


# --- Word -----------------------------------------------------------------------


def _xml(paragraph, xml, *namespaces):
    paragraph._p.append(parse_xml(xml.replace(" ", f" {nsdecls('w', *namespaces)} ", 1)))


def test_docx_structure_and_inline_text(tmp_path):
    doc = Document()
    doc.add_heading("背景", 1)
    doc.add_heading("方法", 2)
    p = doc.add_paragraph("p<0.05 で 10")
    p.add_run("6").font.superscript = True
    p.add_run(" cells, H")
    p.add_run("2").font.subscript = True
    p.add_run("O a|b ")
    _xml(p, '<w:r ><w:sym w:font="Symbol" w:char="F062"/></w:r>')
    p.add_run("-carotene 5 ")
    p.add_run("\uf06d").font.name = "Symbol"
    p.add_run("g")
    doc.add_paragraph("箇条1", style="List Bullet")
    doc.add_paragraph("箇条2", style="List Bullet")
    doc.add_paragraph("番号1", style="List Number")
    doc.add_paragraph("番号2", style="List Number")
    doc.save(tmp_path / "a.docx")
    text = to_markdown(tmp_path / "a.docx")
    assert text == (
        "# 元ファイル: a.docx\n\n## 背景\n\n### 方法\n\np<0.05 で 10^6 cells, H2O a|b β-carotene 5 µg\n\n"
        "- 箇条1\n- 箇条2\n1. 番号1\n2. 番号2\n"
    )


def test_docx_tables(tmp_path):
    doc = Document()
    table = doc.add_table(3, 3)
    for r, row in enumerate([["群", "n", "体積"], ["対照", "8", "a|b\n2行目"], ["", "7", "1100"]]):
        for c, value in enumerate(row):
            table.cell(r, c).text = value
    table.cell(1, 0).merge(table.cell(2, 0))
    doc.add_table(1, 1).cell(0, 0).text = "枠として使われた表"
    doc.save(tmp_path / "a.docx")
    plain = to_markdown(tmp_path / "a.docx")
    assert "| 対照 | 8 | a\\|b<br>2行目 |\n|  | 7 | 1100 |\n\n枠として使われた表" in plain
    filled = to_markdown(tmp_path / "a.docx", "--fill-merged")
    assert "| 対照 | 7 | 1100 |" in filled and "1 セル" in filled


def test_docx_changes_hidden_text_boxes_and_math(tmp_path):
    doc = Document()
    p = doc.add_paragraph("本文")
    _xml(p, '<w:ins w:id="1" w:author="a"><w:r><w:t>追加</w:t></w:r></w:ins>')
    _xml(p, '<w:del w:id="2" w:author="a"><w:r><w:delText>削除</w:delText></w:r></w:del>')
    p.add_run("隠し").font.hidden = True
    box = "<w:txbxContent><w:p><w:r><w:t>枠の中</w:t></w:r></w:p></w:txbxContent>"
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml"'
    wps = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
    _xml(
        doc.add_paragraph("枠の前"),
        f'<w:r {mc} {wps}><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx>{box}</wps:txbx></w:drawing>'
        f"</mc:Choice><mc:Fallback><w:pict><v:textbox>{box}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r>",
    )
    math = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
    t = lambda s: f"<m:r><m:t>{s}</m:t></m:r>"
    doc.add_paragraph()._p.append(parse_xml(
        f"<m:oMath {math}>{t('V=')}<m:f><m:num>{t('L')}<m:sSup><m:e>{t('W')}</m:e><m:sup>{t('2')}</m:sup></m:sSup></m:num>"
        f"<m:den>{t('2')}</m:den></m:f></m:oMath>"
    ))  # fmt: skip
    doc.save(tmp_path / "a.docx")
    text = to_markdown(tmp_path / "a.docx")
    assert "本文追加\n" in text and "削除は除いた" in text and "隠し文字が 1" in text
    assert text.count("枠の中") == 1 and text.index("枠の前") < text.index("枠の中")
    assert "V=(LW^2)/(2)" in text


def test_docx_footnotes(tmp_path):
    import zipfile

    doc = Document()
    _xml(doc.add_paragraph("本文"), '<w:r ><w:footnoteReference w:id="5"/></w:r>')
    doc.save(tmp_path / "base.docx")
    notes = f"<w:footnotes {nsdecls('w')}><w:footnote w:id=\"5\"><w:p><w:r><w:t>脚注の*文*</w:t></w:r></w:p></w:footnote></w:footnotes>"
    relation = '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
    with zipfile.ZipFile(tmp_path / "base.docx") as src, zipfile.ZipFile(tmp_path / "a.docx", "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "word/_rels/document.xml.rels":
                data = data.replace(b"</Relationships>", relation.encode() + b"</Relationships>")
            dst.writestr(name, data)
        dst.writestr("word/footnotes.xml", notes)
    assert to_markdown(tmp_path / "a.docx").endswith("本文[^1]\n\n[^1]: 脚注の\\*文\\*\n")


# --- PowerPoint -----------------------------------------------------------------


def test_pptx_order_notes_and_hidden_slides(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[1])
    slide.shapes.title.text = "結果"
    frame = slide.placeholders[1].text_frame
    frame.text = "要点"
    detail = frame.add_paragraph()
    detail.text, detail.level = "詳細", 1
    slide.notes_slide.notes_text_frame.text = "話す内容"
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide._element.set("show", "0")
    for x, y, text in ((5, 1, "右上"), (0.5, 1.05, "左上"), (0.5, 3, "下")):
        slide.shapes.add_textbox(Inches(x), Inches(y), Inches(2), Inches(0.5)).text_frame.text = text
    group = slide.shapes.add_group_shape()
    group.shapes.add_textbox(Inches(1), Inches(4), Inches(2), Inches(0.5)).text_frame.text = "グループ内"
    deck.save(tmp_path / "a.pptx")
    assert to_markdown(tmp_path / "a.pptx") == (
        "# 元ファイル: a.pptx\n\n## スライド 1: 結果\n\n- 要点\n   - 詳細\n\n［ノート］話す内容\n\n"
        "## スライド 2（非表示）\n\n左上\n\n右上\n\n下\n\nグループ内\n"
    )


def test_pptx_chart_values_and_tables(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    line = CategoryChartData()
    line.categories = ["D0", "D7", "D14"]
    line.add_series("Control", (100, 220.5, None))
    line.add_series("Drug", (100, 0.1, 160))
    slide.shapes.add_chart(XL_CHART_TYPE.LINE, 0, 0, Inches(4), Inches(2), line)
    scatter = XyChartData()
    first, second = scatter.add_series("S1"), scatter.add_series("S2")
    first.add_data_point(1, 2.5)
    first.add_data_point(3, 4)
    second.add_data_point(2, 9)
    slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, 0, Inches(3), Inches(4), Inches(2), scatter)
    table = slide.shapes.add_table(2, 2, 0, Inches(6), Inches(4), Inches(1)).table
    table.cell(0, 0).text = "結合"
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(1, 1).text = "x"
    deck.save(tmp_path / "a.pptx")
    text = to_markdown(tmp_path / "a.pptx", "--fill-merged")
    assert "| 項目 | Control | Drug |\n| --- | ---: | ---: |\n| D0 | 100 | 100 |\n| D7 | 220.5 | 0.1 |\n| D14 |  | 160 |" in text
    assert "| X | S1 | X | S2 |" in text and "| 1 | 2.5 | 2 | 9 |" in text
    assert "| 結合 | 結合 |" in text


# --- PDF ------------------------------------------------------------------------


def _paper(path):
    width, height = A4

    def margins(canvas, doc):
        canvas.setFont("Helvetica", 8)
        canvas.drawString(60, height - 25, "Running title")
        canvas.drawString(60, 25, f"Journal 2024 page {doc.page}")

    left, right = Frame(50, 50, 240, height - 110), Frame(305, 50, 240, height - 110)
    doc = BaseDocTemplate(str(path), pagesize=A4, invariant=1)
    doc.addPageTemplates([PageTemplate("two", [left, right], onPage=margins)])
    body = lambda mark: Paragraph(" ".join(f"{mark}{i} the knock-down of GAPDH reduced plant growth." for i in range(12)), STYLES["BodyText"])
    table = Table([["Group", "n"], ["Control", "8"], ["Drug-A", "a|b"]])
    table.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
    plain = Table([["Primer", "Sequence"], ["GAPDH-F", "ATGC"], ["GAPDH-R", "TTGA"]])
    doc.build([
        Paragraph("Introduction", STYLES["Heading1"]), body("La"), Paragraph("Methods", STYLES["Heading1"]), body("Lb"), FrameBreak(),
        body("Ra"), Paragraph("Table 1. Volume.", STYLES["BodyText"]), table, body("Rb"), plain, PageBreak(),
        Paragraph("10<super>6</super> cells, H<sub>2</sub>O (mean ± SD)", STYLES["BodyText"]), PageBreak(), body("Z"),
    ])  # fmt: skip
    return path


def test_pdf_columns_headings_tables_and_margins(tmp_path):
    text = to_markdown(_paper(tmp_path / "a.pdf"))
    marks = ["## Introduction", "La0", "La11", "## Methods", "Lb0", "Lb11", "Ra0", "Table 1. Volume.", "| Group | n |", "Rb0", "| Primer | Sequence |", "<!-- p.2 -->", "10^6 cells, H2O (mean ± SD)", "Z0"]  # fmt: skip
    positions = [text.index(mark) for mark in marks]
    assert positions == sorted(positions)
    assert "| Drug-A | a\\|b |" in text and "| GAPDH-R | TTGA |" in text
    assert text.count("Running title") == 1 and text.count("Journal 2024") == 1
    assert "knock-down" in text and "knockdown" not in text
    assert "出力できませんでした" not in text


def test_pdf_never_drops_text(tmp_path):
    _paper(tmp_path / "a.pdf")
    text = to_markdown(tmp_path / "a.pdf")
    words = re.findall(r"\w+", text)
    with pymupdf.open(tmp_path / "a.pdf") as pdf:
        expected = [w for page in pdf for w in re.findall(r"\w+", page.get_text())]
    margins = {"Running", "title", "Journal", "2024", "page"}
    for word in set(expected) - margins - {"106"}:  # 106 は「10 の 6 乗」がつながったもの
        assert words.count(word) >= expected.count(word), word


def test_pdf_scans_and_passwords(tmp_path, caplog):
    pdf = pymupdf.open()
    pdf.new_page().insert_text((72, 72), "text on page one")
    pixmap = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 50, 50))
    pdf.new_page().insert_image(pymupdf.Rect(0, 0, 300, 300), pixmap=pixmap)
    pdf.save(tmp_path / "partly.pdf")
    text = to_markdown(tmp_path / "partly.pdf")
    assert "文字情報のないページがあります（スキャン画像など）: 2 ページ" in text and "画像 1 点" in text
    pdf.delete_page(0)
    pdf.save(tmp_path / "scan.pdf")
    locked = pymupdf.open()
    locked.new_page().insert_text((72, 72), "secret")
    locked.save(tmp_path / "locked.pdf", encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="y")
    (tmp_path / "broken.pdf").write_bytes(b"x")
    summary = convert([tmp_path / n for n in ("scan.pdf", "locked.pdf", "broken.pdf")])
    assert [f.split(":")[0] for f in summary.failures] == ["scan.pdf", "locked.pdf", "broken.pdf"]
    assert "OCR" in summary.failures[0] and "パスワード" in summary.failures[1] and "PDF として読めません" in summary.failures[2]


# --- 共通 -----------------------------------------------------------------------


def test_pdf_exported_from_office_is_not_converted_twice(tmp_path):
    Document().save(tmp_path / "report.docx")
    _paper(tmp_path / "report.pdf")
    _paper(tmp_path / "paper.pdf")
    summary = convert([tmp_path])
    assert sorted(p.name for p in summary.written) == ["paper.md", "report.md"]
    assert summary.skipped == ["report.pdf（report.docx を変換したため）"]
    # 自分で選んだときは変換する
    assert [p.name for p in convert([tmp_path / "report.pdf"], tmp_path / "out").written] == ["report.md"]


def test_protected_office_files_are_reported(tmp_path):
    for name in ("a.docx", "a.pptx"):
        (tmp_path / name).write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 100)
    (tmp_path / "b.docx").write_bytes(b"x")
    failures = convert([tmp_path]).failures
    assert len(failures) == 3 and sum("パスワード" in f for f in failures) == 2


def test_token_estimate_counts_digits_and_japanese(tmp_path):
    (tmp_path / "a.md").write_text("abcd efgh 1234 腫瘍", "utf-8")
    assert estimate_tokens(tmp_path / "a.md") == 2 + 4 + 2

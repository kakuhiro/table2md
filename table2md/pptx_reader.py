"""PowerPoint (.pptx) の読み込み。スライドごとに、文字、表、グラフの数値、ノートを残す。"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterator
from pathlib import Path
from xml.etree.ElementTree import fromstring

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

from .base import Cell, ConversionError, Document, ReadOptions, is_ole
from .markdown import bullet, format_paragraph, format_table, heading, join_blocks
from .office import alternate, attribute, chart_rows, child, fix_symbols, math_text, plain_text, superscript, tag

_TITLES = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE)
_FOOTERS = (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER)
_BODIES = (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.VERTICAL_BODY, PP_PLACEHOLDER.VERTICAL_OBJECT)
_SAME_ROW = 200_000  # 上端の差がこれ以内（約 5.5 mm）の図形は、横並びとみなす


def read(path: Path, options: ReadOptions) -> Document:
    if is_ole(path):
        raise ConversionError("パスワードで保護されています。PowerPoint で保護を解除してください")
    try:
        deck = Presentation(str(path))
    except Exception as error:
        raise ConversionError(f"PowerPoint のファイルとして読めません（{type(error).__name__}）") from error
    return _Deck(options.fill_merged).read(deck)


class _Deck:
    def __init__(self, fill_merged: bool) -> None:
        self._fill_merged = fill_merged
        self._counts: defaultdict[str, int] = defaultdict(int)

    def read(self, deck) -> Document:
        blocks: list[str] = []
        for number, slide in enumerate(deck.slides, 1):
            title_shape = next((s for s in slide.shapes if _placeholder(s) in _TITLES), None)
            title = " ".join(_lines(title_shape)) if title_shape is not None else ""
            hidden = "（非表示）" if slide._element.get("show") in ("0", "false") else ""
            blocks.append(heading(2, f"スライド {number}{hidden}" + (f": {title}" if title else "")))
            for shape in _reading_order(slide.shapes):
                is_title = title_shape is not None and shape._element is title_shape._element
                if not is_title and _placeholder(shape) not in _FOOTERS:
                    blocks += self._shape(shape)
            blocks += self._unlisted(slide.shapes._spTree)
            if slide.has_notes_slide and (frame := slide.notes_slide.notes_text_frame) is not None:
                if notes := "\n".join(filter(None, (_inline(p._p).strip() for p in frame.paragraphs))):
                    blocks.append(format_paragraph(f"［ノート］{notes}"))
        warnings = []
        if self._counts["image"]:
            warnings.append(f"画像 {self._counts['image']} 点の中身は含まれていません。")
        if self._counts["chart"]:
            warnings.append(f"数値を読み取れないグラフが {self._counts['chart']} 点あります。")
        if self._counts["filled"]:
            warnings.append(f"結合セルの値を、元は空の {self._counts['filled']} セルにも入れています。")
        return Document(join_blocks(blocks), warnings)

    def _shape(self, shape) -> Iterator[str]:
        if shape._element.tag.endswith("}grpSp"):
            for inner in _reading_order(shape.shapes):
                yield from self._shape(inner)
            yield from self._unlisted(shape._element)
        elif getattr(shape, "has_table", False):
            yield self._table(shape.table)
        elif getattr(shape, "has_chart", False):
            title, rows = chart_rows(fromstring(shape.chart.part.blob))
            if rows:
                yield format_paragraph(f"［グラフ］{title}")
                yield format_table(rows)
            else:
                self._counts["chart"] += 1
        elif shape._element.tag.endswith("}graphicFrame"):
            yield from self._diagram(shape)
        elif shape._element.tag.endswith("}pic"):
            self._counts["image"] += 1
            if description := attribute(shape._element.nvPicPr.cNvPr, "descr").strip():
                yield format_paragraph(f"［画像の説明］{description}")
        elif shape.has_text_frame:
            yield from self._text(shape)

    def _text(self, shape) -> Iterator[str]:
        is_body = _placeholder(shape) in _BODIES
        items, plain = [], []
        for paragraph in shape.text_frame.paragraphs:
            text = _inline(paragraph._p).strip()
            if not text:
                continue
            properties = child(paragraph._p, "pPr")
            marked = any(child(properties, name) is not None for name in ("buChar", "buAutoNum", "buBlip"))
            if marked or (is_body and child(properties, "buNone") is None):
                if plain:
                    items.append(format_paragraph("\n".join(plain)))
                    plain = []
                items.append(bullet(paragraph.level, text))
            else:
                plain.append(text)
        if plain:
            items.append(format_paragraph("\n".join(plain)))
        yield "\n".join(items)

    def _table(self, table) -> str:
        rows: list[list[Cell]] = [[None] * len(table.columns) for _ in table.rows]
        for r in range(len(table.rows)):
            for c in range(len(table.columns)):
                cell = table.cell(r, c)
                if cell.is_spanned:
                    continue
                text = "\n".join(filter(None, (_inline(p._p).strip() for p in cell.text_frame.paragraphs)))
                rows[r][c] = text
                if cell.is_merge_origin and self._fill_merged and text:
                    for i in range(cell.span_height):
                        for j in range(cell.span_width):
                            rows[r + i][c + j] = text
                    self._counts["filled"] += cell.span_height * cell.span_width - 1
        return format_table(rows)

    def _diagram(self, shape) -> Iterator[str]:
        """SmartArt。文字は別の部品に入っている。"""
        references = [e for e in shape._element.iter() if tag(e) == "relIds"]
        for reference in references:
            data = fromstring(shape.part.related_part(attribute(reference, "dm")).blob)
            points = [e for e in data.iter() if tag(e) == "pt"]
            yield "\n".join(bullet(0, text) for p in points if (text := plain_text(p)))
        if not references:
            self._counts["chart"] += 1

    def _unlisted(self, tree) -> Iterator[str]:
        """数式入りの図形など、python-pptx が一覧に出さない図形。"""
        for wrapper in (e for e in tree if tag(e) == "AlternateContent"):
            for element in alternate(wrapper):
                texts = [_inline(p).strip() for p in element.iter() if tag(p) == "p" and len(p)]
                if any(texts):
                    yield format_paragraph("\n".join(filter(None, texts)))
                elif tag(element) == "graphicFrame":
                    self._counts["chart"] += 1


def _placeholder(shape):
    return shape.placeholder_format.type if shape.is_placeholder else None


def _reading_order(shapes) -> list:
    """上から下、同じ高さなら左から右。PowerPoint の内部の順序は作成順なので使わない。"""
    remaining = sorted(shapes, key=lambda s: (s.top or 0, s.left or 0))
    ordered = []
    while remaining:
        top = remaining[0].top or 0
        row = [s for s in remaining if (s.top or 0) - top <= _SAME_ROW]
        ordered += sorted(row, key=lambda s: s.left or 0)
        remaining = remaining[len(row) :]
    return ordered


def _lines(shape) -> list[str]:
    return [text for p in shape.text_frame.paragraphs if (text := _inline(p._p).strip())]


def _inline(paragraph) -> str:
    parts: list[str] = []
    raised = ""
    for element in paragraph:
        name, text, is_raised = tag(element), "", False
        if name in ("r", "fld"):
            properties = child(element, "rPr")
            font = attribute(child(properties, "latin"), "typeface")
            text = fix_symbols(getattr(child(element, "t"), "text", "") or "", font)
            is_raised = int(attribute(properties, "baseline", "0").rstrip("%") or 0) > 0
        elif name == "br":
            text = "\n"
        elif name == "AlternateContent":
            text = "".join(map(math_text, alternate(element)))
        elif name == "m":
            text = math_text(element)
        if is_raised:
            raised += text
        elif text:
            parts += [superscript(raised), text]
            raised = ""
    return "".join([*parts, superscript(raised)])

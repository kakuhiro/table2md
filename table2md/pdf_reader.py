"""PDF の読み込み。段組みの順序、見出し、表、上付き文字を組み立て直す。

PDF に入っているのは「この位置にこの文字」という情報だけで、段落や表はない。文字の
取り出しは PyMuPDF に任せ、組み立てた後に、元の文字がすべて残っているかを確かめる。
"""

from __future__ import annotations

import re
import warnings
from collections import Counter
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path

with warnings.catch_warnings():
    warnings.simplefilter("ignore")  # 部品の内部で出る、利用者に関係のない警告
    import pymupdf

from .base import Cell, ConversionError, Document
from .markdown import bullet, format_paragraph, format_table, heading, join_blocks
from .office import fix_symbols, superscript

if hasattr(pymupdf, "no_recommend_layout"):
    pymupdf.no_recommend_layout()  # 追加パッケージの案内を画面に出させない
pymupdf.TOOLS.mupdf_display_errors(False)

_FLAGS = pymupdf.TEXT_PRESERVE_WHITESPACE | pymupdf.TEXT_MEDIABOX_CLIP  # 合字 (ﬁ) は fi に分ける
_SUPERSCRIPT, _BOLD = 1, 16
_CJK = re.compile("[　-ヿ㐀-鿿＀-￯]")
_BULLET = re.compile("^[•●○◦▪■□‣·–]\\s+")


@dataclass
class _Segment:
    """横に続いた文字のまとまり。MuPDF の 1 行にあたる。"""

    x0: float
    y0: float
    x1: float
    y1: float
    spans: list[dict]

    @property
    def size(self) -> float:
        return max((s["size"] for s in self.spans if s["text"].strip()), default=0.0)


@dataclass
class _Item:
    """読み順に並べる単位。段落か表。"""

    x0: float
    y0: float
    x1: float
    y1: float
    rows: list[list[_Segment]] = field(default_factory=list)
    table: list[list[Cell]] | None = None

    @property
    def text(self) -> str:
        return " ".join(_row_text(row) for row in self.rows)


def read(path: Path) -> Document:
    try:
        pdf = pymupdf.open(path, filetype="pdf")
    except Exception as error:
        raise ConversionError("PDF として読めません（破損している可能性があります）") from error
    with pdf:
        if pdf.needs_pass:
            raise ConversionError("パスワードで保護されています。保護を解除した PDF を使ってください")
        return _read(pdf)


def _read(pdf) -> Document:
    pages: list[list[_Item]] = []
    expected: list[Counter[str]] = []
    images = annotations = 0
    for page in pdf:
        items, characters = _page_items(page)
        pages.append(items)
        expected.append(characters)
        images += len(page.get_image_info())
        annotations += sum(1 for w in page.widgets() or () if w.field_value) + sum(
            1 for a in page.annots(types=(pymupdf.PDF_ANNOT_FREE_TEXT, pymupdf.PDF_ANNOT_TEXT)) or ()
        )
    if not any(expected):
        raise ConversionError("文字情報がありません。紙をスキャンした画像の PDF とみられ、文字の読み取り (OCR) が必要です")

    notices = []
    if empty := [str(n) for n, characters in enumerate(expected, 1) if not characters]:
        notices.append(f"文字情報のないページがあります（スキャン画像など）: {', '.join(empty)} ページ")
    if images:
        notices.append(f"画像 {images} 点の中身は含まれていません（図や写真、画像として貼られた表など）。")
    if annotations:
        notices.append(f"注釈やフォームの記入 {annotations} 件は含まれていません。")

    removed = _remove_repeated_margins(pages)
    if removed:
        notices.append("各ページで繰り返されるヘッダーやフッターは、最初の 1 回だけ残しました。")
    style = _Style(pages)
    blocks = []
    produced: Counter[str] = Counter()
    for number, items in enumerate(pages, 1):
        rendered, characters = style.render(items)
        produced += characters
        blocks += [f"<!-- p.{number} -->", *rendered]

    # ハイフンは行末の分かち書きで減るため、数えない
    lost = sum(expected, Counter()) - produced - removed
    if missing := sum(count for c, count in lost.items() if c not in "-­‐"):
        notices.append(f"元の文字のうち {missing} 文字を出力できませんでした。元の PDF を確認してください。")
    if broken := produced["�"]:
        notices.append(f"文字コードの情報がなく、正しく読めない文字が {broken} 個あります（� と表示）。")
    return Document(join_blocks(blocks), notices)


def _characters(text: str) -> Counter[str]:
    return Counter("".join(text.split()))


# --- ページの文字を段落と表に分ける -------------------------------------------------


def _page_items(page) -> tuple[list[_Item], Counter[str]]:
    blocks: list[list[_Segment]] = []
    rotated: list[_Item] = []
    characters: Counter[str] = Counter()
    for block in page.get_text("dict", flags=_FLAGS)["blocks"]:
        segments = []
        for line in block.get("lines", ()):
            for span in line["spans"]:
                span["text"] = fix_symbols(span["text"], span["font"])
                characters += _characters(span["text"])
            if not any(s["text"].strip() for s in line["spans"]):
                continue
            segment = _Segment(*line["bbox"], line["spans"])
            if abs(line["dir"][1]) > 0.1:  # グラフの縦軸の名前など
                rotated.append(_Item(*line["bbox"], rows=[[segment]]))
            else:
                segments.append(segment)
        if segments:
            blocks.append(segments)

    tables, blocks = _tables(page, blocks)
    items = [_item(rows) for segments in blocks for rows in _split_by_style(_rows(segments))]
    return _reading_order([*_join_plain_tables(items), *tables, *rotated]), characters


def _item(rows: list[list[_Segment]]) -> _Item:
    segments = [s for row in rows for s in row]
    return _Item(
        min(s.x0 for s in segments), min(s.y0 for s in segments),
        max(s.x1 for s in segments), max(s.y1 for s in segments), rows,
    )  # fmt: skip


def _rows(segments: Iterable[_Segment]) -> list[list[_Segment]]:
    """同じ高さのものを 1 行にまとめる。添字や、離れた表の列が別々になっていることがある。"""
    rows: list[list[_Segment]] = []
    for segment in sorted(segments, key=lambda s: -s.size):  # 大きい文字を基準に、添字を寄せる
        for row in rows:
            base = row[0]
            overlap = min(base.y1, segment.y1) - max(base.y0, segment.y0)
            apart = all(min(s.x1, segment.x1) - max(s.x0, segment.x0) < 0.3 * (segment.x1 - segment.x0) for s in row)
            if overlap > 0.5 * (segment.y1 - segment.y0) and apart:
                row.append(segment)
                break
        else:
            rows.append([segment])
    return [sorted(row, key=lambda s: s.x0) for row in sorted(rows, key=lambda r: r[0].y0)]


def _split_by_style(rows: list[list[_Segment]]) -> Iterator[list[list[_Segment]]]:
    """見出しと本文が 1 つのまとまりになっていれば、文字の大きさや太さの変わり目で分ける。"""

    def style(row: list[_Segment]) -> tuple[float, bool]:
        spans = [s for segment in row for s in segment.spans if s["text"].strip()]
        return max(s["size"] for s in spans), all(s["flags"] & _BOLD for s in spans)

    current = [rows[0]]
    for row in rows[1:]:
        (size, bold), (last_size, last_bold) = style(row), style(current[-1])
        if bold != last_bold or abs(size - last_size) > 0.1 * last_size:
            yield current
            current = []
        current.append(row)
    yield current


def _tables(page, blocks: list[list[_Segment]]) -> tuple[list[_Item], list[list[_Segment]]]:
    """罫線のある表を取り出す。中の文字をすべて 1 つのセルに割り当てられたものだけを採用する。"""
    try:
        found = page.find_tables().tables
    except Exception:  # 図形が複雑なページで失敗しても、文字は段落として残る
        found = []
    tables = []
    for table in found:
        box = pymupdf.Rect(table.bbox)
        cells = [[None if c is None else pymupdf.Rect(c) for c in row.cells] for row in table.rows]
        if len(cells) < 2 or max(map(len, cells)) < 2:
            continue
        contents: dict[tuple[int, int], list[_Segment]] = {}
        complete = True
        for segment in (s for block in blocks for s in block):
            for part in _split_by_cell(segment, cells) if box.intersects(pymupdf.Rect(segment.x0, segment.y0, segment.x1, segment.y1)) else ():
                position, piece = part
                if position is not None:
                    contents.setdefault(position, []).append(piece)
                elif box.contains(_center(piece)):
                    complete = False
        size = sum(len(row) for row in cells)
        if not complete or len(contents) < 0.4 * size or len({r for r, _ in contents}) < 2 or len({c for _, c in contents}) < 2:
            continue
        rows: list[list[Cell]] = [
            ["\n".join(_row_text(r) for r in _rows(contents[r, c])) if (r, c) in contents else None for c in range(len(row))]
            for r, row in enumerate(cells)
        ]
        remaining = []
        for block in blocks:
            kept = []
            for segment in block:
                outside = [s for s in segment.spans if not box.contains(_span_center(s))]
                if len(outside) == len(segment.spans):
                    kept.append(segment)
                elif any(s["text"].strip() for s in outside):
                    kept.append(_segment(outside))
            if kept:
                remaining.append(kept)
        blocks = remaining
        tables.append(_Item(*box, table=rows))
    return tables, blocks


def _split_by_cell(segment: _Segment, cells) -> list[tuple[tuple[int, int] | None, _Segment]]:
    """1 行がいくつかのセルにまたがっていれば、文字のまとまりごとに分ける。"""
    parts: dict[tuple[int, int] | None, list[dict]] = {}
    for span in segment.spans:
        if span["text"].strip():
            center = _span_center(span)
            position = next(
                ((r, c) for r, row in enumerate(cells) for c, cell in enumerate(row) if cell and cell.contains(center)), None
            )
            parts.setdefault(position, []).append(span)
    return [(position, _segment(spans)) for position, spans in parts.items()]


def _segment(spans: list[dict]) -> _Segment:
    boxes = [s["bbox"] for s in spans]
    return _Segment(min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes), spans)


def _center(segment: _Segment) -> pymupdf.Point:
    return pymupdf.Point((segment.x0 + segment.x1) / 2, (segment.y0 + segment.y1) / 2)


def _span_center(span: dict) -> pymupdf.Point:
    x0, y0, x1, y1 = span["bbox"]
    return pymupdf.Point((x0 + x1) / 2, (y0 + y1) / 2)


def _cells(row: list[_Segment]) -> list[list[_Segment]]:
    """1 行を、大きく空いた所で分ける。"""
    groups = [[row[0]]]
    for segment in row[1:]:
        previous = groups[-1][-1]
        if segment.x0 - previous.x1 > max(segment.size, previous.size):
            groups.append([segment])
        else:
            groups[-1].append(segment)
    return groups


def _join_plain_tables(items: list[_Item]) -> list[_Item]:
    """罫線のない表。列の数が同じで、列の位置もそろった行が 3 行以上続くものを表とみなす。"""
    result: list[_Item] = []
    run: list[tuple[list[_Segment], list[list[_Segment]]]] = []

    def flush() -> None:
        if len(run) >= 3:
            item = _item([row for row, _ in run])
            item.rows, item.table = [], [[_row_text(cell) for cell in cells] for _, cells in run]
            result.append(item)
        else:
            result.extend(_item([row]) for row, _ in run)
        run.clear()

    for item in sorted(items, key=lambda i: (i.y0, i.x0)):
        if not all(len(_cells(row)) >= 2 for row in item.rows):
            flush()
            result.append(item)
            continue
        for row in item.rows:
            cells = _cells(row)
            if run:
                last_row, last = run[-1]
                gap = row[0].y0 - last_row[0].y1
                aligned = len(last) == len(cells) and all(
                    min(a[-1].x1, b[-1].x1) > max(a[0].x0, b[0].x0) for a, b in zip(last, cells)
                )
                if not aligned or gap > 2 * row[0].size or gap < -row[0].size:
                    flush()
            run.append((row, cells))
    flush()
    return result


# --- 読み順 ---------------------------------------------------------------------


def _reading_order(items: list[_Item]) -> list[_Item]:
    """段組みを左の段から順に読む。段をまたぐ題名や図表は、その位置で区切りになる。"""
    items = sorted(items, key=lambda i: (i.y0, i.x0))
    gutter = _gutter(items)
    if gutter is None:
        return items
    ordered: list[_Item] = []
    left: list[_Item] = []
    right: list[_Item] = []
    for item in [*items, None]:
        if item is not None and item.x1 <= gutter:
            left.append(item)
        elif item is not None and item.x0 >= gutter:
            right.append(item)
        else:
            ordered += [*_reading_order(left), *_reading_order(right)]
            left, right = [], []
            if item is not None:
                ordered.append(item)
    return ordered


def _gutter(items: list[_Item]) -> float | None:
    """左右の段を分ける縦の空き。なければ None。"""
    if len(items) < 2:
        return None
    start, end = min(i.x0 for i in items), max(i.x1 for i in items)
    best = None
    for x in sorted({i.x0 - 1 for i in items if i.x0 > start + 0.2 * (end - start)}):
        left = [i for i in items if i.x1 <= x]
        right = [i for i in items if i.x0 >= x]
        if not left or not right:
            continue
        # 両側に、まとまった量の文章が、同じ高さに並んでいること
        shared = min(max(i.y1 for i in left), max(i.y1 for i in right)) - max(min(i.y0 for i in left), min(i.y0 for i in right))
        lengths = [sum(len(i.text) if i.table is None else 100 for i in side) for side in (left, right)]
        if shared <= 0 or min(lengths) < 150:
            continue
        crossing = sum(i.y1 - i.y0 for i in items if i.x0 < x < i.x1)
        height = max(i.y1 for i in items) - min(i.y0 for i in items)
        if crossing < 0.6 * height and (best is None or crossing < best[0]):
            best = (crossing, x)
    return best and best[1]


# --- Markdown にする --------------------------------------------------------------


def _remove_repeated_margins(pages: list[list[_Item]]) -> Counter[str]:
    """ページの上端と下端で繰り返される文字を、最初の 1 回を残して取り除く。"""
    seen: dict[str, list[tuple[int, _Item]]] = {}
    for number, items in enumerate(pages):
        if not items:
            continue
        top, bottom = min(i.y0 for i in items), max(i.y1 for i in items)
        margin = 0.07 * (bottom - top)
        for item in items:
            if item.table is None and (item.y1 < top + margin or item.y0 > bottom - margin) and len(item.text) < 200:
                seen.setdefault(re.sub(r"\d+", "#", item.text.strip()), []).append((number, item))
    removed: Counter[str] = Counter()
    for found in seen.values():
        count = len({number for number, _ in found})
        if count >= 3 or (count == 2 and len(pages) <= 3):
            for number, item in found[1:]:
                pages[number] = [i for i in pages[number] if i is not item]
                removed += _characters("".join(s["text"] for row in item.rows for g in row for s in g.spans))
    return removed


class _Style:
    """文書全体を見て、本文の文字の大きさ、見出しの段階、使われている単語を決める。"""

    def __init__(self, pages: list[list[_Item]]) -> None:
        sizes: Counter[float] = Counter()
        bold: Counter[bool] = Counter()
        self._words: set[str] = set()
        for item in (i for items in pages for i in items):
            for row in item.rows:
                self._words.update(re.findall(r"[^\W\d_]+(?:-[^\W\d_]+)*(?!-?$)", _row_text(row).lower()))
                for span in (s for segment in row for s in segment.spans):
                    length = len(span["text"].strip())
                    sizes[_rounded(span["size"])] += length
                    bold[bool(span["flags"] & _BOLD)] += length
        self._body = sizes.most_common(1)[0][0] if sizes else 10.0
        self._bold_body = bold[True] > bold[False]
        larger = {
            _rounded(item.rows[0][0].size) for items in pages for item in items if item.rows and self._is_large(item)
        }
        self._levels = {size: min(level, 5) for level, size in enumerate(sorted(larger, reverse=True), 2)}

    def _is_large(self, item: _Item) -> bool:
        sizes = [s.size for row in item.rows for s in row[:1]]
        return min(sizes) >= 1.12 * self._body and len(item.text) < 250 and re.search(r"[^\W\d_]{2}", item.text) is not None

    def _level(self, item: _Item) -> int | None:
        if self._is_large(item):
            return self._levels.get(_rounded(item.rows[0][0].size), 5)
        spans = [s for row in item.rows for g in row for s in g.spans if s["text"].strip()]
        text = item.text.strip()
        is_heading = (
            not self._bold_body
            and len(item.rows) == 1
            and len(text) <= 90
            and not text.endswith((".", ",", ":", ";", "。"))
            and not re.match(r"(Table|Fig|表|図)", text)
            and re.search(r"[^\W\d_]{3}|[぀-鿿]{2}", text)
            and all(s["flags"] & _BOLD for s in spans)
        )
        return min(max(self._levels.values(), default=1) + 1, 6) if is_heading else None

    def render(self, items: list[_Item]) -> tuple[list[str], Counter[str]]:
        blocks: list[str] = []
        produced: Counter[str] = Counter()
        previous = ""  # 段や図で切れた文の、前半
        for item in items:
            if item.table is not None:
                produced += _characters("".join(str(c) for row in item.table for c in row if c))
                blocks.append(format_table(item.table))
                previous = ""
                continue
            text = self._join(item.rows)
            produced += _characters(text)
            if (level := self._level(item)) is not None:
                blocks.append(heading(level, text))
                previous = ""
            elif previous and re.match("[a-z(]", text) and len(item.rows) > 1:
                joined = self._join_lines(previous, text)
                blocks[-1] = self._block(joined)
                previous = joined if _is_unfinished(joined) else ""
            else:
                blocks.append(self._block(text))
                previous = text if _is_unfinished(text) and len(item.rows) > 1 else ""
        return blocks, produced

    @staticmethod
    def _block(text: str) -> str:
        lines = text.split("\n")
        if any(_BULLET.match(line) for line in lines):
            return "\n".join(bullet(0, _BULLET.sub("", line)) if _BULLET.match(line) else format_paragraph(line) for line in lines)
        return format_paragraph(text)

    def _join(self, rows: list[list[_Segment]]) -> str:
        """段落の行をつなぐ。箇条書きと、表のように空きのある行は、行を分けたままにする。"""
        result = ""
        keep_break = False
        for row in rows:
            cells = _cells(row)
            text = " | ".join(_row_text(cell) for cell in cells) if len(cells) > 1 and not _BULLET.match(_row_text(row) + " ") else _row_text(row)
            separate = len(cells) > 1 or bool(_BULLET.match(text))
            if not result:
                result = text
            elif separate or keep_break:
                result += "\n" + text
            else:
                result = self._join_lines(result, text)
            keep_break = len(cells) > 1 and not _BULLET.match(text)
        return result

    def _join_lines(self, first: str, second: str) -> str:
        if _CJK.match(first[-1:]) and _CJK.match(second[:1]):
            return first + second
        if re.search(r"[^\W_][-‐­]$", first):
            head, tail = re.search(r"([\w-]*)[-‐­]$", first)[1], re.match(r"[\w-]*", second)[0]
            is_word = head.isalpha() and tail[:1].islower()
            if first.endswith("­") or (is_word and f"{head}-{tail}".lower() not in self._words):
                return first[:-1] + second  # com-/puter → computer
            return first + second  # knock-/down, COVID-/19
        return f"{first} {second}"


def _is_unfinished(text: str) -> bool:
    return len(text) > 40 and re.search(r"[.!?:。)\]”’\"]$", text) is None


def _rounded(size: float) -> float:
    return round(size * 2) / 2


def _row_text(row: list[_Segment]) -> str:
    """1 行の文字列。小さくて上にずれた文字は、上付きとして ^ を付ける。"""
    spans = [s for segment in row for s in segment.spans]
    main = max((s for s in spans if s["text"].strip()), key=lambda s: (_rounded(s["size"]), len(s["text"])), default=None)
    parts: list[str] = []
    raised = ""
    end = None
    for span in spans:
        text = span["text"]
        if end is not None and span["bbox"][0] - end > 0.2 * span["size"] and not (parts and parts[-1].endswith(" ")):
            text = " " + text
        end = span["bbox"][2]
        is_small = span["size"] < 0.85 * main["size"] if main else False
        is_above = main is not None and span["origin"][1] < main["origin"][1] - 0.15 * main["size"]
        if text.strip() and (is_above and is_small or span["flags"] & _SUPERSCRIPT and is_above):
            raised += text
        else:
            parts += [superscript(raised.strip()), text]
            raised = ""
    return re.sub(r"[ \t ]+", " ", "".join([*parts, superscript(raised.strip())])).strip()

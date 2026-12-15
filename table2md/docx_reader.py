"""Word (.docx) の読み込み。見出し、箇条書き、表、脚注、テキストボックス、グラフを残す。"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterable, Iterator
from pathlib import Path
from xml.etree.ElementTree import Element

from .base import Cell, Document, ReadOptions
from .markdown import bullet, format_paragraph, format_table, heading, join_blocks
from .office import (
    Package, alternate, attribute, chart_rows, child, fix_symbols, math_text, superscript, symbol, tag,
)  # fmt: skip

_NOTE_MARK = 0xE000  # 脚注の番号を、エスケープが済むまで置いておく文字


def read(path: Path, options: ReadOptions) -> Document:
    package = Package(path, "Word")
    try:
        return _Docx(package, options).read()
    finally:
        package.close()


class _Docx:
    def __init__(self, package: Package, options: ReadOptions) -> None:
        self._package = package
        self._fill_merged = options.fill_merged
        self._main = next(t for kind, t in package.related("").values() if kind == "officeDocument")
        self._related = package.related(self._main)
        self._styles = _styles(package.xml(self._part("styles")))
        self._numbering = _Numbering(package.xml(self._part("numbering")))
        self._note_ids: list[tuple[str, str]] = []  # 本文に現れた順の (種類, id)
        self._pending: list[str] = []  # 段落に付いているテキストボックスやグラフ
        self._counts: defaultdict[str, int] = defaultdict(int)

    def _part(self, kind: str) -> str:
        return next((target for k, target in self._related.values() if k == kind), "")

    def read(self) -> Document:
        body = child(self._package.xml(self._main), "body")
        blocks = list(self._blocks(body))
        notes = {kind: self._package.xml(self._part(f"{kind}s")) for kind in ("footnote", "endnote")}
        number = 0
        while number < len(self._note_ids):  # 脚注の中の脚注で増えることがある
            kind, identifier = self._note_ids[number]
            note = next((n for n in _each(notes[kind]) if attribute(n, "id") == identifier), None)
            text = " ".join(self._blocks(note)).strip() if note is not None else ""
            number += 1
            blocks.append(f"[^{number}]: {text}")
        return Document(_restore_notes(join_blocks(blocks)), self._warnings())

    def _warnings(self) -> list[str]:
        found = []
        if self._counts["image"]:
            found.append(f"画像 {self._counts['image']} 点の中身は含まれていません。")
        if self._counts["change"]:
            found.append(f"変更履歴が {self._counts['change']} か所あります。追加は反映し、削除は除いた状態で出力しました。")
        if comments := list(_each(self._package.xml(self._part("comments")))):
            found.append(f"コメント {len(comments)} 件は含まれていません。")
        if self._counts["hidden"]:
            found.append(f"隠し文字が {self._counts['hidden']} か所あり、出力していません。")
        if self._counts["filled"]:
            found.append(f"結合セルの値を、元は空の {self._counts['filled']} セルにも入れています。")
        return found

    # --- 本文の構造 ---

    def _blocks(self, container: Element | None) -> Iterator[str]:
        for element in _each(container):
            match tag(element):
                case "p":
                    yield self._paragraph(element)
                    pending, self._pending = self._pending, []
                    yield from pending
                case "tbl":
                    yield self._table(element)
                case "sdt":
                    yield from self._blocks(child(element, "sdtContent"))
                case "AlternateContent":
                    yield from self._blocks(alternate(element))
                case "ins" | "moveTo" | "customXml":
                    yield from self._blocks(element)

    def _paragraph(self, paragraph: Element) -> str:
        text = self._inline(paragraph).strip()
        properties = child(paragraph, "pPr")
        style = self._styles.get(attribute(child(properties, "pStyle"), "val"), _Style())
        outline = attribute(child(properties, "outlineLvl"), "val")
        level = int(outline) if outline.isdigit() else style.level
        own = child(properties, "numPr")
        number_id = attribute(child(own, "numId"), "val") or style.number_id
        depth = attribute(child(own, "ilvl"), "val") or style.depth
        if not text:
            return ""
        label = self._numbering.next_label(number_id, int(depth or 0)) if number_id else None
        if level is not None and level < 9:
            return heading(level + 2, f"{label} {text}" if label else text)
        if label is not None:
            return bullet(int(depth or 0), text, label)
        return format_paragraph(text)

    def _inline(self, container: Element) -> str:
        parts: list[str] = []
        raised = ""  # 続いている上付き文字は、^ を 1 つだけ付けてまとめる
        for element in container:
            name = tag(element)
            if name == "r":
                text, is_raised = self._run(element)
            elif name in ("del", "moveFrom"):
                self._counts["change"] += 1
                continue
            elif name in ("oMath", "oMathPara"):
                text, is_raised = math_text(element), False
            elif name == "AlternateContent":
                text, is_raised = self._inline(alternate(element)), False
            elif name in ("hyperlink", "ins", "moveTo", "smartTag", "fldSimple", "sdt", "sdtContent", "customXml", "dir", "bdo"):
                self._counts["change"] += name in ("ins", "moveTo")
                text, is_raised = self._inline(element), False
            else:
                continue
            if is_raised:
                raised += text
            elif text:
                parts += [superscript(raised), text]
                raised = ""
        return "".join([*parts, superscript(raised)])

    def _run(self, run: Element) -> tuple[str, bool]:
        properties = child(run, "rPr")
        hidden = child(properties, "vanish")
        if hidden is not None and attribute(hidden, "val", "1") not in ("0", "false"):
            self._counts["hidden"] += any(tag(e) == "t" for e in run)
            return "", False
        font = attribute(child(properties, "rFonts"), "ascii")
        parts = []
        for element in run:
            match tag(element):
                case "t":
                    parts.append(fix_symbols(element.text or "", font))
                case "tab" | "ptab":
                    parts.append(" ")
                case "br" | "cr":
                    parts.append("\n" if attribute(element, "type") not in ("page", "column") else " ")
                case "noBreakHyphen":
                    parts.append("-")
                case "sym":
                    parts.append(symbol(int(attribute(element, "char", "20"), 16), attribute(element, "font")))
                case "footnoteReference" | "endnoteReference" as name:
                    self._note_ids.append((name.removesuffix("Reference"), attribute(element, "id")))
                    parts.append(chr(_NOTE_MARK + len(self._note_ids)))
                case "AlternateContent":
                    for drawing in alternate(element):
                        self._drawing(drawing)
                case "drawing" | "pict" | "object":
                    self._drawing(element)
        return "".join(parts), attribute(child(properties, "vertAlign"), "val") == "superscript"

    def _drawing(self, drawing: Element) -> None:
        """図の中のテキストボックスとグラフは、段落のすぐ後に出す。"""
        for element in _outside_text_boxes(drawing):
            name = tag(element)
            if name == "txbxContent":
                outer, self._pending = self._pending, []
                inner = list(self._blocks(element))
                self._pending = outer + inner
            elif name == "chart" and (target := self._related.get(attribute(element, "id"))):
                title, rows = chart_rows(self._package.xml(target[1]))
                if rows:
                    self._pending += [format_paragraph(f"［グラフ］{title}"), format_table(rows)]
            elif name in ("pic", "imagedata"):
                self._counts["image"] += 1
            elif name == "docPr" and (description := attribute(element, "descr").strip()):
                self._pending.append(format_paragraph(f"［画像の説明］{description}"))

    # --- 表 ---

    def _table(self, table: Element) -> str:
        rows: list[list[Cell]] = []
        origins: dict[int, str] = {}  # 縦に結合中の列 → 値
        for row in (e for e in _unwrap(table) if tag(e) == "tr"):
            cells: list[Cell] = [None] * int(attribute(child(row, "trPr", "gridBefore"), "val", "0"))
            for cell in (e for e in _unwrap(row) if tag(e) == "tc"):
                properties = child(cell, "tcPr")
                span = int(attribute(child(properties, "gridSpan"), "val", "1"))
                merge = child(properties, "vMerge")
                column = len(cells)
                if merge is not None and attribute(merge, "val", "continue") == "continue":
                    text, filled = origins.get(column, ""), span
                else:
                    text, filled = self._cell(cell), span - 1
                    origins.pop(column, None)
                    if merge is not None:
                        origins[column] = text
                if self._fill_merged:
                    self._counts["filled"] += filled if text else 0
                    cells += [text] * span
                else:
                    cells += [text if filled == span - 1 else None] + [None] * (span - 1)
            rows.append(cells)
        if len(rows) == 1 and len(rows[0]) == 1:  # 枠として使われている表
            return format_paragraph(str(rows[0][0] or ""))
        return format_table(rows)

    def _cell(self, cell: Element) -> str:
        lines = []
        for element in _unwrap(cell):
            if tag(element) == "p":
                lines.append(self._inline(element).strip())
            elif tag(element) == "tbl":
                for row in (e for e in _unwrap(element) if tag(e) == "tr"):
                    lines.append(" / ".join(self._cell(c) for c in _unwrap(row) if tag(c) == "tc"))
        return "\n".join(filter(None, lines))


def _restore_notes(text: str) -> str:
    return "".join(f"[^{ord(c) - _NOTE_MARK}]" if _NOTE_MARK < ord(c) < _NOTE_MARK + 0x1000 else c for c in text)


def _each(element: Element | None) -> Iterator[Element]:
    return iter(()) if element is None else iter(element)


def _unwrap(container: Iterable[Element]) -> Iterator[Element]:
    """行やセルを包んでいるだけの要素を開く。"""
    for element in container:
        if tag(element) == "sdt":
            yield from _unwrap(_each(child(element, "sdtContent")))
        elif tag(element) in ("ins", "customXml"):
            yield from _unwrap(element)
        elif tag(element) == "AlternateContent":
            yield from _unwrap(alternate(element))
        else:
            yield element


def _outside_text_boxes(element: Element) -> Iterator[Element]:
    yield element
    if tag(element) != "txbxContent":
        for e in alternate(element) if tag(element) == "AlternateContent" else element:
            yield from _outside_text_boxes(e)


# --- スタイルと段落番号 -----------------------------------------------------------


class _Style:
    level: int | None = None  # 見出しの段階（0 始まり）
    number_id = ""
    depth = ""


def _styles(root: Element | None) -> dict[str, _Style]:
    elements = {attribute(e, "styleId"): e for e in _each(root) if tag(e) == "style"}
    found: dict[str, _Style] = {}

    def resolve(identifier: str, seen: frozenset[str] = frozenset()) -> _Style:
        if identifier in found or identifier not in elements or identifier in seen:
            return found.get(identifier, _Style())
        element, style = elements[identifier], _Style()
        parent = resolve(attribute(child(element, "basedOn"), "val"), seen | {identifier})
        outline = attribute(child(element, "pPr", "outlineLvl"), "val")
        style.level = int(outline) if outline.isdigit() else parent.level
        if attribute(child(element, "name"), "val").lower() == "title":
            style.level = 0
        style.number_id = attribute(child(element, "pPr", "numPr", "numId"), "val") or parent.number_id
        style.depth = attribute(child(element, "pPr", "numPr", "ilvl"), "val") or parent.depth
        found[identifier] = style
        return style

    for identifier in elements:
        resolve(identifier)
    return found


class _Numbering:
    """Word が自動で付けている番号。本文には入っていないので、数えて再現する。"""

    def __init__(self, root: Element | None) -> None:
        elements = list(_each(root))
        levels = {
            attribute(a, "abstractNumId"): {int(attribute(v, "ilvl", "0")): v for v in a if tag(v) == "lvl"}
            for a in elements
            if tag(a) == "abstractNum"
        }
        self._abstract = {attribute(n, "numId"): attribute(child(n, "abstractNumId"), "val") for n in elements if tag(n) == "num"}
        self._levels = levels
        self._counters: defaultdict[str, dict[int, int]] = defaultdict(dict)

    def next_label(self, number_id: str, depth: int) -> str | None:
        """番号なら "1.2." など、記号なら空文字列、番号付きでなければ None。"""
        abstract = self._abstract.get(number_id)
        levels = self._levels.get(abstract or "", {})
        if number_id == "0" or depth not in levels:
            return None
        counters = self._counters[abstract]
        start = lambda d: int(attribute(child(levels.get(d), "start"), "val", "1"))
        counters[depth] = counters.get(depth, start(depth) - 1) + 1
        for deeper in [d for d in counters if d > depth]:
            del counters[deeper]
        kind = attribute(child(levels[depth], "numFmt"), "val", "decimal")
        if kind in ("bullet", "none"):
            return ""
        label = attribute(child(levels[depth], "lvlText"), "val")
        for d in range(depth + 1):
            fmt = attribute(child(levels.get(d), "numFmt"), "val", "decimal")
            label = label.replace(f"%{d + 1}", _count(counters.get(d, start(d)), fmt))
        return label


def _count(number: int, kind: str) -> str:
    if kind in ("lowerLetter", "upperLetter"):
        letters = chr(ord("a") + (number - 1) % 26) * ((number - 1) // 26 + 1)
        return letters if kind == "lowerLetter" else letters.upper()
    if kind in ("lowerRoman", "upperRoman"):
        roman, rest = "", number
        for value, sign in zip((1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1), "m cm d cd c xc l xl x ix v iv i".split()):
            count, rest = divmod(rest, value)
            roman += sign * count
        return roman if kind == "lowerRoman" else roman.upper()
    return str(number)

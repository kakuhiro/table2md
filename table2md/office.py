"""Word と PowerPoint に共通する部分。記号フォント、数式、グラフの読み取り。"""

from __future__ import annotations

import posixpath
import re
import zipfile
from collections.abc import Iterable, Iterator
from pathlib import Path
from xml.etree import ElementTree
from xml.etree.ElementTree import Element

from .base import Cell, ConversionError, NumericText, is_ole

# Symbol フォントの文字コード。β や µ がこの番号だけで保存されていることがある。
_SYMBOL = dict(zip(range(0x20, 0x7F), " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλµνοπθρστυϖωξψζ{|}∼"))
_SYMBOL |= dict(zip(range(0xA1, 0xF0), "ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑"))
_WINGDINGS = {0xFC: "✓", 0xFB: "✗", 0xFE: "☑", 0xA8: "□", 0xE0: "→", 0xDF: "←", 0xE8: "→", 0xF0: "→", 0xD8: "➢", 0xA7: "▪", 0x6C: "●", 0x6E: "■"}


def tag(element: Element) -> str:
    return element.tag.rpartition("}")[2] if isinstance(element.tag, str) else ""


def attribute(element: Element | None, name: str, default: str = "") -> str:
    """名前空間を問わずに属性を読む（w:val など）。"""
    if element is not None:
        for key, value in element.attrib.items():
            if key.rpartition("}")[2] == name:
                return value
    return default


def child(element: Element | None, *names: str) -> Element | None:
    """names を順にたどった子要素。"""
    for name in names:
        element = None if element is None else next((e for e in element if tag(e) == name), None)
    return element


def symbol(code: int, font: str) -> str:
    """記号フォントの文字を、ふつうの文字に直す。"""
    code = code - 0xF000 if 0xF000 <= code <= 0xF0FF else code
    table = _WINGDINGS if "wingdings" in font.lower() else _SYMBOL
    return table.get(code, "□" if "dings" in font.lower() else chr(code))


def fix_symbols(text: str, font: str = "") -> str:
    """記号フォントの領域 (U+F0xx) にある文字と、Symbol フォントで書かれた文字を直す。"""
    if font.lower() == "symbol":  # この書体では b が β、m が µ と表示される
        return "".join(symbol(ord(c), font) if ord(c) < 0x100 or 0xF000 <= ord(c) <= 0xF0FF else c for c in text)
    return re.sub("[-]", lambda m: symbol(ord(m[0]), font or "Symbol"), text)


def superscript(text: str) -> str:
    """10 の 6 乗が 106 と読めてしまわないよう、上付きの前に ^ を付ける。"""
    return f"^{text}" if text.strip() else text


class Package:
    """.docx や .pptx の中身（ZIP 内の部品と、部品どうしの参照）。"""

    def __init__(self, path: Path, application: str) -> None:
        if is_ole(path):
            raise ConversionError(f"パスワードで保護されています。{application} で保護を解除してください")
        if not zipfile.is_zipfile(path):
            raise ConversionError(f"{application} のファイルとして読めません（破損している可能性があります）")
        self._archive = zipfile.ZipFile(path)
        self._names = set(self._archive.namelist())

    def close(self) -> None:
        self._archive.close()

    def xml(self, name: str) -> Element | None:
        return ElementTree.fromstring(self._archive.read(name)) if name in self._names else None

    def related(self, part: str) -> dict[str, tuple[str, str]]:
        """参照 ID → (種類, 部品の名前)"""
        folder, name = posixpath.split(part)
        relations = self.xml(f"{folder}/_rels/{name}.rels" if folder else f"_rels/{name}.rels")
        found = {}
        for r in relations if relations is not None else ():
            target = r.get("Target", "")
            if r.get("TargetMode") != "External":
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
            found[r.get("Id", "")] = (r.get("Type", "").rpartition("/")[2], target)
        return found


# --- 数式 -----------------------------------------------------------------------


def math_text(element: Element) -> str:
    """数式を 1 行の文字列にする。分数や添字の関係が失われないよう記号で表す。"""
    part = lambda name: math_text(e) if (e := child(element, name)) is not None else ""
    match tag(element):
        case "t":
            return element.text or ""
        case "f":
            return f"({part('num')})/({part('den')})"
        case "sSup":
            return f"{part('e')}^{_group(part('sup'))}"
        case "sSub":
            return f"{part('e')}_{_group(part('sub'))}"
        case "sSubSup":
            return f"{part('e')}_{_group(part('sub'))}^{_group(part('sup'))}"
        case "rad":
            return f"{part('deg')}√({part('e')})"
        case "nary":
            sign = attribute(child(element, "naryPr", "chr"), "val", "∫")
            return f"{sign}_{_group(part('sub'))}^{_group(part('sup'))} {part('e')}"
        case "d":
            return f"({', '.join(math_text(e) for e in element if tag(e) == 'e')})"
        case name if name.endswith("Pr"):
            return ""
    return "".join(map(math_text, element))


def _group(text: str) -> str:
    return text if len(text) <= 1 else f"({text})"


# --- グラフ ---------------------------------------------------------------------


def chart_rows(chart: Element) -> tuple[str, list[list[Cell]]]:
    """グラフの表題と、元になっている数値の表。"""
    plot = next((e for e in chart.iter() if tag(e) == "plotArea"), None)
    title = child(chart, "chart", "title")
    columns: list[list[Cell]] = []
    for series in (e for e in (plot.iter() if plot is not None else ()) if tag(e) == "ser"):
        name = " ".join(_points(child(series, "tx")).values()) or f"系列 {len(columns) + 1}"
        labels = _points(child(series, "cat") if child(series, "cat") is not None else child(series, "xVal"))
        is_scatter = child(series, "xVal") is not None
        if labels and (not columns or list(labels.values()) != columns[0][1:] or is_scatter != (columns[0][0] == "X")):
            # 横軸が同じ系列は、1 つの列を共有する
            last = next((c for c in reversed(columns) if c[0] in ("X", "項目")), None)
            column = _column("X" if is_scatter else "項目", labels)
            if last is None or last[1:] != column[1:]:
                columns.append(column)
        values = _points(child(series, "val") if child(series, "val") is not None else child(series, "yVal"))
        columns.append(_column(name, values))
        if sizes := _points(child(series, "bubbleSize")):
            columns.append(_column(f"{name}（大きさ）", sizes))
        for bars in (e for e in series if tag(e) == "errBars"):
            for sign, side in (("+", "plus"), ("-", "minus")):
                if errors := _points(child(bars, side)):
                    columns.append(_column(f"{name}（誤差{sign}）", errors))
    height = max(map(len, columns), default=0)
    rows = [[column[i] if i < len(column) else None for column in columns] for i in range(height)]
    return plain_text(title) if title is not None else "", rows


def _points(source: Element | None) -> dict[int, str]:
    """番号 → 値。値のない点は番号が飛ぶ。"""
    found: dict[int, str] = {}
    if source is not None:
        levels = [e for e in source.iter() if tag(e) == "lvl"] or [source]
        for level in reversed(levels):  # 2 段の項目名は、外側から順につなぐ
            current = ""
            points = {int(p.get("idx", 0)): child(p, "v") for p in level.iter() if tag(p) == "pt"}
            for index in sorted(points):
                current = points[index].text or "" if points[index] is not None else ""
                found[index] = f"{found[index]} / {current}" if index in found and len(levels) > 1 else current
        if not found and (v := next((e for e in source.iter() if tag(e) == "v"), None)) is not None:
            found[0] = v.text or ""
    return found


def _column(header: str, points: dict[int, str]) -> list[Cell]:
    cells: list[Cell] = [header]
    for index in range(max(points, default=-1) + 1):
        value = points.get(index, "")
        try:
            number = float(value)
            # グラフの値は 0.10000000000000001 のように書かれる。同じ値の最短の表記に直す。
            cells.append(NumericText(value if value.lstrip("-").isdigit() else repr(number)))
        except ValueError:
            cells.append(value or None)
    return cells


def plain_text(element: Element) -> str:
    """書式を外した文字列。段落の境目は空白にする。"""
    paragraphs = [e for e in element.iter() if tag(e) == "p"] or [element]
    return " ".join(filter(None, ("".join(t.text or "" for t in p.iter() if tag(t) == "t").strip() for p in paragraphs)))


def alternate(element: Element) -> Iterable[Element]:
    """mc:AlternateContent は同じ内容を 2 通り持つので、片方だけを使う。"""
    for name in ("Choice", "Fallback"):
        if (version := child(element, name)) is not None and len(version):
            return version
    return ()


def iter_visible(element: Element) -> Iterator[Element]:
    """同じ内容の重複と、削除済みの変更履歴を除いて、全要素を順にたどる。"""
    if tag(element) in ("del", "moveFrom", "instrText"):
        return
    yield element
    for e in alternate(element) if tag(element) == "AlternateContent" else element:
        yield from iter_visible(e)

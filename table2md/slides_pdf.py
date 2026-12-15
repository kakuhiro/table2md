"""PowerPoint のスライドを、このパソコンの LibreOffice で PDF にする。

画面を出さずに動かした LibreOffice は macOS のフォントを見つけられず、日本語の文字を
警告なしに空白にする。そのためフォントの場所を渡し、できた PDF も毎回検査する。
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
import unicodedata
import zipfile
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape

from .base import ConversionError, is_ole

SUFFIXES = (".pptx", ".pptm", ".ppt")
TIMEOUT_SECONDS = 600

_FONT_CACHE = Path.home() / "Library/Caches/table2md/fontconfig"
_FONT_FOLDERS = ("/System/Library/Fonts", "/System/Library/AssetsV2", "/Library/Fonts", "~/Library/Fonts")

# Windows や Office にしかないフォントの代わりに使う、印象の近い macOS のフォント
_GOTHIC, _MINCHO = "Hiragino Sans", "Hiragino Mincho ProN"
_SUBSTITUTES = {
    (
        "メイリオ", "Meiryo", "Meiryo UI", "ＭＳ ゴシック", "ＭＳ Ｐゴシック", "MS Gothic", "MS PGothic", "MS UI Gothic",
        "BIZ UDゴシック", "BIZ UDPゴシック", "BIZ UDGothic", "BIZ UDPGothic", "HG丸ｺﾞｼｯｸM-PRO", "HGPｺﾞｼｯｸE",
    ): (_GOTHIC,),
    ("ＭＳ 明朝", "ＭＳ Ｐ明朝", "MS Mincho", "MS PMincho"): (_MINCHO,),
    ("游ゴシック", "游ゴシック体", "游ゴシック Medium", "游ゴシック Light", "Yu Gothic", "Yu Gothic Medium", "Yu Gothic Light", "Yu Gothic UI"):
        ("YuGothic", _GOTHIC),
    ("游明朝", "游明朝体", "Yu Mincho"): ("YuMincho", _MINCHO),
    ("Aptos", "Aptos Display", "Segoe UI"): ("Helvetica Neue", "Arial", _GOTHIC),
}  # fmt: skip
# LibreOffice が同じ字幅のフォントを持つか、macOS に同じ書体があるため、知らせる必要がないもの
_EQUIVALENT = re.compile(r"Calibri|Cambria|游|Yu (Gothic|Mincho)|Hiragino|ヒラギノ|Wingdings|Symbol", re.IGNORECASE)

# 外部の画像を参照するスライドがあっても、通信させない
_NO_NETWORK = '(version 1)(allow default)(deny network-outbound (remote ip "*:*"))(deny network-inbound (local ip "*:*"))'

_INSPECT_PDF = """
ObjC.import('Quartz');
function run(argv) {
    const d = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(argv[0]));
    return d.isNil() ? '0' : String(d.pageCount);
}
"""
_LIST_FONTS = "ObjC.import('AppKit'); JSON.stringify(ObjC.deepUnwrap($.NSFontManager.sharedFontManager.availableFontFamilies))"


@dataclass
class PdfSummary:
    written: list[Path] = field(default_factory=list)
    failures: list[str] = field(default_factory=list)
    existing: list[Path] = field(default_factory=list)
    notices: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class _Deck:
    visible: int
    hidden: int
    characters: frozenset[str]
    fonts: frozenset[str]


def convert_slides(sources: list[Path], *, overwrite: bool = False) -> PdfSummary:
    """sources（フォルダまたはファイル）を、それぞれ同じフォルダの PDF にする。"""
    summary = PdfSummary()
    claimed: set[Path] = set()
    for path in dict.fromkeys(p for source in sources for p in _input_files(source)):
        target = path.with_suffix(".pdf")
        if target in claimed:  # a.ppt と a.pptx が両方あるとき
            target = path.with_name(f"{path.stem}_{path.suffix[1:].lower()}.pdf")
        claimed.add(target)
        if path.suffix.lower() not in SUFFIXES:
            summary.failures.append(f"{path.name}: PowerPoint のファイルではありません")
        elif target.exists() and not overwrite:
            summary.existing.append(target)
        else:
            try:
                summary.notices += [f"{path.name}: {notice}" for notice in _convert(path, target)]
                summary.written.append(target)
            except Exception as error:  # 1 件の失敗で残りを止めない
                detail = str(error) if isinstance(error, ConversionError) else f"{type(error).__name__}: {error}"
                summary.failures.append(f"{path.name}: {detail}")
    return summary


def _input_files(source: Path) -> list[Path]:
    if not source.is_dir():
        return [source]
    return sorted(
        p for p in source.iterdir() if p.suffix.lower() in SUFFIXES and p.is_file() and not p.name.startswith(("~$", "."))
    )


def _convert(path: Path, target: Path) -> list[str]:
    deck = None
    if path.suffix.lower() != ".ppt":
        deck = _read_deck(path)
        if deck.visible == 0:
            raise ConversionError("表示するスライドがありません")

    with tempfile.TemporaryDirectory(prefix="table2md-") as work:
        # 元のフォルダに LibreOffice のロックファイルを作らせないよう、複製を変換する
        copied = Path(work) / f"slides{path.suffix.lower()}"
        shutil.copyfile(path, copied)
        pdf = _run_libreoffice(copied, Path(work))
        pages = int(_osascript(_INSPECT_PDF, str(pdf)) or 0)
        if pages == 0 or (deck and pages != deck.visible):
            expected = f"スライド {deck.visible} 枚に対し " if deck else ""
            raise ConversionError(f"正しい PDF になりませんでした（{expected}{pages} ページ）")
        notices = _notices(deck, pdf.read_bytes()) if deck else []

        partial = target.with_name(target.name + ".part")
        try:
            shutil.copyfile(pdf, partial)
            os.replace(partial, target)
        finally:
            partial.unlink(missing_ok=True)
    return notices


def _run_libreoffice(source: Path, work: Path) -> Path:
    font_config = work / "fonts.conf"
    font_config.write_text(_font_config(), "utf-8")
    command = [
        str(_find_libreoffice()),
        f"-env:UserInstallation={(work / 'profile').as_uri()}",  # 起動中の LibreOffice と混ざらないよう分ける
        "--headless",
        "--convert-to",
        "pdf:impress_pdf_Export",
        "--outdir",
        str(work / "out"),
        str(source),
    ]
    if Path("/usr/bin/sandbox-exec").exists():
        command = ["/usr/bin/sandbox-exec", "-p", _NO_NETWORK, *command]
    try:
        subprocess.run(
            command, env={**os.environ, "FONTCONFIG_FILE": str(font_config)}, capture_output=True, timeout=TIMEOUT_SECONDS
        )
    except subprocess.TimeoutExpired:
        raise ConversionError(f"{TIMEOUT_SECONDS // 60} 分たっても終わらないため、中止しました") from None
    pdf = work / "out" / f"{source.stem}.pdf"
    if not pdf.exists():
        raise ConversionError("LibreOffice で開けませんでした（破損しているか、パスワード付きの可能性があります）")
    return pdf


def _find_libreoffice() -> Path:
    for folder in (Path("/Applications"), Path.home() / "Applications"):
        program = folder / "LibreOffice.app/Contents/MacOS/soffice"
        if program.exists():
            return program
    raise ConversionError("LibreOffice が必要です。アプリケーションフォルダにインストールしてください")


def _font_config() -> str:
    bundled = _find_libreoffice().parents[1] / "Resources/fonts/truetype"
    _FONT_CACHE.mkdir(parents=True, exist_ok=True)
    folders = "".join(f"<dir>{escape(str(Path(f).expanduser()))}</dir>" for f in (*_FONT_FOLDERS, bundled))
    strings = lambda names: "".join(f"<string>{escape(name)}</string>" for name in names)
    rules = "".join(
        f'<match target="pattern"><test name="family">{strings([name])}</test>'
        f'<edit name="family" mode="assign" binding="strong">{strings(replacements)}</edit></match>'
        for names, replacements in _SUBSTITUTES.items()
        for name in names
    )
    last_resort = f'<match target="pattern"><edit name="family" mode="append_last">{strings([_GOTHIC])}</edit></match>'
    return (
        '<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd">'
        f"<fontconfig>{folders}<cachedir>{escape(str(_FONT_CACHE))}</cachedir>{rules}{last_resort}</fontconfig>"
    )


# --- 元のスライドと、できた PDF の照合 -------------------------------------------


def _read_deck(path: Path) -> _Deck:
    if is_ole(path):
        raise ConversionError("パスワードで保護されています。PowerPoint で保護を解除してください")
    if not zipfile.is_zipfile(path):
        raise ConversionError("PowerPoint のファイルとして読めません（破損している可能性があります）")
    visible = hidden = 0
    characters: set[str] = set()
    fonts: set[str] = set()
    with zipfile.ZipFile(path) as archive:
        targets = {
            r.get("Id"): r.get("Target", "").removeprefix("/ppt/")
            for r in ElementTree.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
        }
        presentation = ElementTree.fromstring(archive.read("ppt/presentation.xml"))
        for item in presentation.iterfind(".//{*}sldIdLst/{*}sldId"):
            relation = next(value for key, value in item.attrib.items() if key.endswith("}id"))
            slide = ElementTree.fromstring(archive.read(f"ppt/{targets[relation]}"))
            if slide.get("show") in ("0", "false"):
                hidden += 1
                continue
            visible += 1
            for text in slide.iterfind(".//{*}t"):
                characters.update(text.text or "")
            fonts |= _typefaces(slide)
        for name in archive.namelist():
            if re.fullmatch(r"ppt/theme/theme1\.xml", name):
                scheme = ElementTree.fromstring(archive.read(name)).find(".//{*}fontScheme")
                fonts |= _typefaces(scheme) if scheme is not None else set()
    return _Deck(visible, hidden, frozenset(characters), frozenset(fonts))


def _typefaces(element: ElementTree.Element) -> set[str]:
    names = {e.get("typeface", "") for tag in ("latin", "ea") for e in element.iterfind(f".//{{*}}{tag}")}
    return {name for name in names if name and not name.startswith("+")}  # + はテーマのフォントの参照


def _notices(deck: _Deck, pdf: bytes) -> list[str]:
    notices = []
    if missing := _missing_characters(deck.characters, pdf):
        shown = "".join(sorted(missing)[:20]) + ("…" if len(missing) > 20 else "")
        notices.append(f"PDF に表示されていない可能性のある文字があります。確認してください（{shown}）")
    if deck.hidden:
        notices.append(f"非表示のスライド {deck.hidden} 枚は含めていません")
    installed = set(json.loads(_osascript(_LIST_FONTS) or "[]"))
    if replaced := sorted(f for f in deck.fonts - installed if not _EQUIVALENT.match(f)):
        notices.append(f"このMacにないフォントを別のもので代用しました（{'、'.join(replaced)}）。配置を確認してください")
    return notices


def _missing_characters(characters: frozenset[str], pdf: bytes) -> set[str]:
    """字形が PDF に入っていない文字を返す。

    描けなかった文字も、PDF の（見えない）テキスト情報には正しく残る。そのため、
    テキストではなく、埋め込まれたフォントの字形の一覧 (ToUnicode) と照合する。
    """
    drawn: set[str] = set()
    for number in set(re.findall(rb"/ToUnicode (\d+) 0 R", pdf)):
        stream = re.search(rb"(?:^|[\r\n])" + number + rb" 0 obj\s*<<.*?>>\s*stream\r?\n", pdf, re.DOTALL)
        table = zlib.decompressobj().decompress(pdf[stream.end() :]) if stream else b""
        for block in re.findall(rb"beginbfchar(.*?)endbfchar", table, re.DOTALL):
            for code in re.findall(rb"<[0-9A-Fa-f]+>\s*<([0-9A-Fa-f]+)>", block):
                drawn.update(bytes.fromhex(code.decode()).decode("utf-16-be", errors="ignore"))
    normalized = set(unicodedata.normalize("NFKC", "".join(drawn))) | drawn
    return {
        c
        for c in characters
        if unicodedata.category(c)[0] not in "ZC"  # 空白、制御文字、記号フォントの独自文字は除く
        and c not in normalized
        and not set(unicodedata.normalize("NFKC", c)) <= normalized
    }


def _osascript(script: str, *args: str) -> str:
    command = ["osascript", "-l", "JavaScript", "-", *args]
    return subprocess.run(command, input=script, capture_output=True, text=True).stdout.strip()

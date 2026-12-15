from __future__ import annotations

import argparse
import logging
import shlex
import sys
from pathlib import Path

from .base import ConversionError, ReadOptions
from .convert import Options, convert, supported_suffixes
from .csv_reader import normalize_encoding


def input_path(text: str) -> Path:
    """ドラッグで入力したパスの '…' や \\ を "…" で囲んでしまっても、実在する場所として読む。"""
    path = Path(text)
    if not path.exists():
        try:
            parts = shlex.split(text)
        except ValueError:  # 引用符が閉じていない
            parts = []
        if len(parts) == 1 and Path(parts[0]).exists():
            return Path(parts[0])
    return path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="table2md",
        description="フォルダ内の Excel、CSV、Word、PowerPoint、PDF を Markdown に変換します。通信は行いません。",
    )
    parser.add_argument("input", type=input_path, help="変換するフォルダ（1 ファイルの指定も可）")
    parser.add_argument("-o", "--output", type=Path, help="出力先フォルダ（既定: 元のファイルと同じフォルダ）")
    parser.add_argument("--encoding", help="CSV の文字コード（例: utf-8, shift_jis）。省略時は自動判別")
    parser.add_argument("--delimiter", default=",", help=r"CSV の区切り文字（既定: ,）。タブは \t")
    parser.add_argument(
        "--header",
        choices=("first-row", "letters"),
        default="first-row",
        help="表の見出し。first-row: 元の 1 行目（既定）、letters: A, B, C…（1 行目もデータの場合）",
    )
    parser.add_argument(
        "--fill-merged",
        action="store_true",
        help="Excel の結合セルの値を、範囲内の空セルにも入れる（既定: 左上のセルだけ）",
    )
    parser.add_argument("--overwrite", action="store_true", help="既にある .md を上書きする")
    args = parser.parse_args(argv)

    if not args.input.exists():
        parser.error(f"見つかりません: {args.input}")
    delimiter = "\t" if args.delimiter == r"\t" else args.delimiter
    if len(delimiter) != 1:
        parser.error("--delimiter には 1 文字を指定してください")
    if args.encoding:
        try:
            normalize_encoding(args.encoding)
        except ConversionError as error:
            parser.error(str(error))

    logging.basicConfig(level=logging.INFO, format="%(message)s", stream=sys.stderr)
    out_dir = args.output or (args.input if args.input.is_dir() else args.input.parent)
    summary = convert(
        [args.input],
        out_dir,
        Options(ReadOptions(args.encoding, delimiter, args.fill_merged), args.header == "first-row", args.overwrite),
    )
    written = len(summary.written)
    if summary.failures:
        logging.error("%d 件は変換できませんでした（上の表示を確認）。%d 件は変換済み", len(summary.failures), written)
    elif written:
        logging.info("成功: %d 件すべてを変換しました", written)
    else:
        logging.warning("変換できるファイル (%s) がありませんでした", supported_suffixes())
    if written:
        logging.info("出力先: %s", out_dir)
    return 1 if summary.failures else 0


if __name__ == "__main__":
    sys.exit(main())

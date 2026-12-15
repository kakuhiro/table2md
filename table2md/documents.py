"""文書 (Word / PowerPoint / PDF) の Reader。

PDF と PowerPoint の部品は読み込みに時間がかかるため、その形式を変換するときだけ使う。
"""

from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path

from .base import Document, Reader, ReadOptions


class DocxReader(Reader):
    suffixes = (".docx", ".docm")

    def tables(self, path: Path, options: ReadOptions) -> Iterator[Document]:
        from .docx_reader import read

        yield read(path, options)


class PptxReader(Reader):
    suffixes = (".pptx", ".pptm")

    def tables(self, path: Path, options: ReadOptions) -> Iterator[Document]:
        from .pptx_reader import read

        yield read(path, options)


class PdfReader(Reader):
    suffixes = (".pdf",)

    def tables(self, path: Path, options: ReadOptions) -> Iterator[Document]:
        from .pdf_reader import read

        yield read(path)

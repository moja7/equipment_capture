"""Extract non-empty DOCX paragraphs and tables."""

from pathlib import Path

from docx import Document

from .schemas import DocxContent


def extract_docx(path: Path) -> DocxContent:
    if path.suffix.lower() != ".docx":
        raise ValueError(f"Expected a .docx file, got: {path}")
    if not path.is_file():
        raise FileNotFoundError(path)

    document = Document(str(path))
    paragraphs = [
        paragraph.text.strip()
        for paragraph in document.paragraphs
        if paragraph.text.strip()
    ]
    tables = [
        [[cell.text.strip() for cell in row.cells] for row in table.rows]
        for table in document.tables
    ]
    return DocxContent(path=path.resolve(), paragraphs=paragraphs, tables=tables)

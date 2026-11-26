"""O‘zbek lotin matnlari va .docx hujjatlarini yangi harflarga (Ö, Ğ, Ş, Ç) o‘giruvchi modul."""

from __future__ import annotations

import gc
import re
from pathlib import Path
from typing import Iterable, Iterator

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.ns import qn
from docx.table import _Cell, Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# Foydalanuvchilar matn va Word fayllarda ishlatadigan barcha apostrof / tutuq belgilari:
# ' (U+0027), ‘ (U+2018), ’ (U+2019), ` (U+0060), ʻ (U+02BB), ʼ (U+02BC),
# ´ (U+00B4), ʹ (U+02B9), ′ (U+2032), ‛ (U+201B)
APOSTROPHES = "\u0027\u2018\u2019\u0060\u02bb\u02bc\u00b4\u02b9\u2032\u201b"

_APOSTROPHE_LETTER_MAP: dict[str, str] = {
    "O": "Ö",
    "o": "ö",
    "G": "Ğ",
    "g": "ğ",
}

_DIGRAPH_MAP: dict[str, str] = {
    "Sh": "Ş",
    "SH": "Ş",
    "sh": "ş",
    "Ch": "Ç",
    "CH": "Ç",
    "ch": "ç",
}

_CONVERSION_PATTERN = re.compile(
    rf"([OoGg])[{re.escape(APOSTROPHES)}]|(Sh|SH|sh|Ch|CH|ch)"
)


def _match_replacement(match: re.Match[str]) -> str:
    """Regex mosligi uchun yangi belgini qaytaradi."""
    base_letter = match.group(1)
    if base_letter is not None:
        return _APOSTROPHE_LETTER_MAP[base_letter]
    digraph = match.group(2)
    return _DIGRAPH_MAP[digraph]


def convert_text(text: str) -> str:
    """Lotin yozuvidagi o‘zbek matnini Ö, Ğ, Ş, Ç belgilariga o‘giradi.

    Qo‘llab-quvvatlanadigan almashtirishlar:
      - O‘, O' (barcha apostrof turlari bilan) -> Ö; o‘, o' -> ö
      - G‘, G' (barcha apostrof turlari bilan) -> Ğ; g‘, g' -> ğ
      - Sh, SH -> Ş; sh -> ş
      - Ch, CH -> Ç; ch -> ç
    """
    if not text:
        return text
    return _CONVERSION_PATTERN.sub(_match_replacement, text)


def _collect_paragraph_runs(paragraph: Paragraph) -> list[Run]:
    """Paragrafdagi barcha bevosita va giperhavola ichidagi run elementlarini tartib bilan yig‘adi."""
    runs: list[Run] = []
    for child in paragraph._p:
        if child.tag == qn("w:r"):
            runs.append(Run(child, paragraph))
        elif child.tag == qn("w:hyperlink"):
            for subchild in child:
                if subchild.tag == qn("w:r"):
                    runs.append(Run(subchild, paragraph))
    return runs


def convert_paragraph(paragraph: Paragraph) -> bool:
    """Paragraf matnini run formatlashini saqlagan holda konvertatsiya qiladi.

    Bir nechta run orasiga bo‘lingan harf birikmalarini (masalan, ``O`` + ``'``,
    ``S`` + ``h``, ``C`` + ``h``) ham to‘g‘ri birlashtirib almashtiradi:
    yangi belgi birinchi run'da (asosiy harf formatida) qoladi, ikkinchi
    run'dan esa ortiqcha belgi olib tashlanadi.

    Qaytaradi:
        Paragrafda kamida bitta run o‘zgartirilgan bo‘lsa ``True``, aks holda ``False``.
    """
    runs = _collect_paragraph_runs(paragraph)
    if not runs:
        return False

    run_texts = [run.text for run in runs]
    full_text = "".join(run_texts)
    if not full_text:
        return False

    matches = list(_CONVERSION_PATTERN.finditer(full_text))
    if not matches:
        return False

    chars = list(full_text)
    for match in matches:
        start, end = match.span()
        chars[start] = _match_replacement(match)
        for idx in range(start + 1, end):
            chars[idx] = ""

    changed = False
    cursor = 0
    for run, old_text in zip(runs, run_texts):
        length = len(old_text)
        new_text = "".join(chars[cursor : cursor + length])
        cursor += length
        if new_text != old_text:
            run.text = new_text
            changed = True

    return changed


def _iter_table_paragraphs(table: Table) -> Iterator[Paragraph]:
    """Jadval va uning ichidagi barcha ichki (nested) jadvallar paragraflarini beradi."""
    seen_cells: set[object] = set()
    for row in table.rows:
        for cell in row.cells:
            cell_key = cell._tc
            if cell_key in seen_cells:
                continue
            seen_cells.add(cell_key)
            yield from _iter_cell_paragraphs(cell)


def _iter_cell_paragraphs(cell: _Cell) -> Iterator[Paragraph]:
    """Jadval katagi ichidagi paragraf va ichki jadvallarni aylanib chiqadi."""
    yield from cell.paragraphs
    for nested_table in cell.tables:
        yield from _iter_table_paragraphs(nested_table)


def _iter_container_paragraphs(paragraphs: Iterable[Paragraph], tables: Iterable[Table]) -> Iterator[Paragraph]:
    """Paragraflar va jadvallar to‘plamidan barcha paragraflarni beradi."""
    yield from paragraphs
    for table in tables:
        yield from _iter_table_paragraphs(table)


def _iter_textbox_paragraphs(document: DocumentObject) -> Iterator[Paragraph]:
    """Hujjatdagi matn qutilari (textbox) ichidagi paragraflarni topadi."""
    for p_elem in document.element.xpath(".//w:txbxContent//w:p"):
        yield Paragraph(p_elem, document._body)


def convert_docx(input_path: str | Path, output_path: str | Path) -> Path:
    """``.docx`` hujjatidagi barcha matnlarni konvertatsiya qilib yangi faylga saqlaydi.

    Qamrab olinadigan qismlar:
      - Asosiy matn paragraflari
      - Jadvallar va ichki jadvallar kataklari
      - Sarlavha (header) va pastki kolontitul (footer) matnlari
      - Matn qutilari (textbox) ichidagi paragraflar
    """
    src = Path(input_path)
    dst = Path(output_path)

    doc = Document(str(src))
    try:
        # Asosiy tanadagi paragraflar va jadvallar
        for paragraph in _iter_container_paragraphs(doc.paragraphs, doc.tables):
            convert_paragraph(paragraph)

        # Sarlavha va kolontitullar (har bir bo‘lim uchun)
        for section in doc.sections:
            header_footer_parts = (
                section.header,
                section.footer,
                section.first_page_header,
                section.first_page_footer,
                section.even_page_header,
                section.even_page_footer,
            )
            for part in header_footer_parts:
                if not part.is_linked_to_previous:
                    for paragraph in _iter_container_paragraphs(part.paragraphs, part.tables):
                        convert_paragraph(paragraph)

        # Shakl / rasm ichidagi matn qutilari
        for paragraph in _iter_textbox_paragraphs(doc):
            convert_paragraph(paragraph)

        dst.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dst))
    finally:
        # lxml XML daraxtini darhol xotiradan bo‘shatish (512 MB RAM cheklovi uchun)
        del doc
        gc.collect()

    return dst

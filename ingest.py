"""Skrip ingestion untuk mengekstrak dokumen pedoman BPS (PDF, Excel, Word)
di folder ./dokumen ke ChromaDB lokal.

Format yang didukung:
    .pdf, .xlsx, .xls, .docx, .doc

Penggunaan:
    python ingest.py           # Sinkronisasi inkremental (hanya memproses file baru/berubah)
    python ingest.py --rebuild # Hapus indeks lama dan proses ulang semua dokumen
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import logging
import re
import shutil
import subprocess
import tempfile
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import docx
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
import pymupdf
import openpyxl
import xlrd

from rag_common import (
    MAX_EMBED_BATCH_SIZE,
    create_genai_client,
    embed_texts,
    get_chroma_client,
    get_or_create_collection,
    load_settings,
)

logging.basicConfig(
    format="%(asctime)s [%(levelname)s] %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("ingest")

SUPPORTED_EXTENSIONS = {".pdf", ".xlsx", ".xls", ".docx", ".doc"}

CHAPTER_HEADING_RE = re.compile(
    r"^(BAB\s+(?:[IVXLCDM]+|\d+)|BAGIAN\s+(?:[IVXLCDM]+|\d+)|KELOMPOK\s+\d+|LAMPIRAN(?:\s+[A-Z0-9]+)?)\b(?:\s*[:.\-–—]\s*(.*)|\s+(.*))?$",
    re.IGNORECASE,
)
TOC_PAGE_MARKER_RE = re.compile(
    r"\bDAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|SINGKATAN)\b",
    re.IGNORECASE,
)
DOT_LEADER_RE = re.compile(r"(?:\.{3,}|…{2,})\s*\d+\s*$")
ISOLATED_PAGE_NUM_RE = re.compile(
    r"^(?:[-–—\s]*(?:Halaman|Hal\.?)?\s*([ivxlcdm]+|\d{1,4})[-–—\s]*)$",
    re.IGNORECASE,
)


@dataclass
class PageRecord:
    """Representasi teks dan metadata satu halaman PDF."""

    pdf_page: int
    printed_page: str
    bab: str
    text: str


@dataclass
class TextSegment:
    """Potongan teks kontinu dalam satu bab yang bisa melintasi batas halaman."""

    bab: str
    start_page: int
    end_page: int
    start_printed_page: str
    end_printed_page: str
    text: str


@dataclass
class PreparedChunk:
    """Satu chunk siap embedding beserta metadata lokasi lintas format."""

    text: str
    bab: str
    page: int
    page_end: int
    printed_page: str
    doc_type: str


def compute_file_sha256(file_path: Path) -> str:
    """Menghitung hash SHA-256 berkas dokumen untuk deteksi perubahan pedoman."""
    hasher = hashlib.sha256()
    with file_path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def _clean_line(line: str) -> str:
    return re.sub(r"[ \t]+", " ", line).strip()


def _clean_page_text(raw_text: str) -> str:
    """Membersihkan teks tanpa merusak struktur baris dan paragraf."""
    lines = [_clean_line(line) for line in raw_text.splitlines()]
    cleaned_lines: list[str] = []
    blank_streak = 0
    for line in lines:
        if not line:
            blank_streak += 1
            if blank_streak <= 1 and cleaned_lines:
                cleaned_lines.append("")
        else:
            blank_streak = 0
            cleaned_lines.append(line)
    return "\n".join(cleaned_lines).strip()


def _extract_printed_page(lines: list[str]) -> str:
    """Mendeteksi nomor halaman cetak dari baris awal atau akhir halaman secara konservatif."""
    non_empty = [line for line in lines if line]
    if not non_empty:
        return ""

    candidates = []
    if len(non_empty) >= 1:
        candidates.append(non_empty[-1])
        candidates.append(non_empty[0])
    if len(non_empty) >= 2:
        candidates.append(non_empty[-2])

    for candidate in candidates:
        if len(candidate) > 20:
            continue
        match = ISOLATED_PAGE_NUM_RE.match(candidate)
        if match:
            val = match.group(1)
            if val.isdigit() and int(val) > 1500:
                continue
            return val
    return ""


def _build_toc_chapter_map(doc: pymupdf.Document) -> dict[int, str]:
    """Membangun peta halaman PDF -> judul bab dari bookmark/TOC bawaan PDF jika tersedia."""
    toc_map: dict[int, str] = {}
    try:
        toc = doc.get_toc(simple=True)
    except Exception:
        return toc_map

    for level, title, page_num in toc:
        if page_num < 1:
            continue
        clean_title = _clean_line(title)
        if not clean_title:
            continue
        if CHAPTER_HEADING_RE.match(clean_title) or level == 1:
            toc_map.setdefault(page_num, clean_title)
    return toc_map


def _detect_chapter_on_page(lines: list[str]) -> str | None:
    """Mendeteksi heading BAB/BAGIAN/LAMPIRAN dari teks halaman (mengabaikan Daftar Isi)."""
    non_empty = [line for line in lines if line]
    if not non_empty:
        return None

    head_sample = "\n".join(non_empty[:6])
    if TOC_PAGE_MARKER_RE.search(head_sample):
        return None

    for idx, line in enumerate(non_empty[:20]):
        if DOT_LEADER_RE.search(line):
            continue
        match = CHAPTER_HEADING_RE.match(line)
        if not match:
            continue

        prefix = match.group(1).upper()
        inline_title = (match.group(2) or match.group(3) or "").strip()
        if inline_title:
            return f"{prefix} - {inline_title}"

        if idx + 1 < len(non_empty):
            next_line = non_empty[idx + 1]
            if (
                len(next_line) <= 90
                and not DOT_LEADER_RE.search(next_line)
                and not CHAPTER_HEADING_RE.match(next_line)
                and not ISOLATED_PAGE_NUM_RE.match(next_line)
            ):
                return f"{prefix} - {next_line}"
        return prefix

    return None


def extract_pdf_pages(pdf_path: Path, *, log_label: str | None = None) -> list[PageRecord]:
    """Mengekstrak teks per halaman beserta metadata bab dan nomor halaman via PyMuPDF."""
    pages: list[PageRecord] = []
    short_pages: list[int] = []

    with pymupdf.open(pdf_path) as doc:
        toc_chapters = _build_toc_chapter_map(doc)
        current_bab = "Halaman Awal / Pendahuluan"

        for page_idx, page in enumerate(doc):
            pdf_page = page_idx + 1
            if pdf_page in toc_chapters:
                current_bab = toc_chapters[pdf_page]

            raw_text = page.get_text("text", sort=True)
            cleaned_text = _clean_page_text(raw_text)
            if not cleaned_text:
                short_pages.append(pdf_page)
                continue

            if len(cleaned_text) < 40:
                short_pages.append(pdf_page)

            lines = cleaned_text.splitlines()
            detected_bab = _detect_chapter_on_page(lines)
            if detected_bab:
                current_bab = detected_bab

            printed_page = _extract_printed_page(lines)
            pages.append(
                PageRecord(
                    pdf_page=pdf_page,
                    printed_page=printed_page,
                    bab=current_bab,
                    text=cleaned_text,
                )
            )

    if short_pages:
        logger.warning(
            "%s memiliki %d halaman kosong/sangat sedikit teks (kemungkinan scan/gambar): %s",
            log_label or pdf_path.name,
            len(short_pages),
            short_pages[:15],
        )
    return pages


def build_chapter_segments(
    pages: list[PageRecord],
    *,
    max_segment_pages: int = 2,
    max_segment_chars: int = 3500,
) -> list[TextSegment]:
    """Menggabungkan halaman berurutan dalam bab yang sama secara terbatas agar halaman tetap akurat."""
    segments: list[TextSegment] = []
    for page_rec in pages:
        marker = f"[Hal. PDF {page_rec.pdf_page}"
        if page_rec.printed_page and page_rec.printed_page != str(page_rec.pdf_page):
            marker += f" / Buku {page_rec.printed_page}"
        marker += "]"
        annotated_text = f"{marker}\n{page_rec.text}"

        can_merge = (
            bool(segments)
            and segments[-1].bab == page_rec.bab
            and (page_rec.pdf_page - segments[-1].start_page) < max_segment_pages
            and len(segments[-1].text) < max_segment_chars
            and len(annotated_text) < max_segment_chars
        )
        if can_merge:
            prev = segments[-1]
            prev.end_page = page_rec.pdf_page
            if page_rec.printed_page:
                prev.end_printed_page = page_rec.printed_page
            prev.text = f"{prev.text}\n\n{annotated_text}"
        else:
            segments.append(
                TextSegment(
                    bab=page_rec.bab,
                    start_page=page_rec.pdf_page,
                    end_page=page_rec.pdf_page,
                    start_printed_page=page_rec.printed_page,
                    end_printed_page=page_rec.printed_page,
                    text=annotated_text,
                )
            )
    return segments


def _split_long_block(block: str, max_len: int) -> list[str]:
    """Memecah blok teks panjang pada batas kalimat atau spasi."""
    if len(block) <= max_len:
        return [block]

    parts: list[str] = []
    start = 0
    while start < len(block):
        end = min(len(block), start + max_len)
        if end < len(block):
            split_at = max(
                block.rfind(". ", start + max_len // 2, end),
                block.rfind("; ", start + max_len // 2, end),
                block.rfind("\n", start + max_len // 2, end),
                block.rfind(" ", start + max_len // 2, end),
            )
            if split_at > start:
                end = split_at + 1
        piece = block[start:end].strip()
        if piece:
            parts.append(piece)
        start = end
    return parts


def chunk_page_text(text: str, chunk_size: int, chunk_overlap: int) -> list[str]:
    """Memecah teks menjadi beberapa chunk dengan overlap kontekstual."""
    if len(text) <= chunk_size:
        return [text]

    paragraphs = [p.strip() for p in text.split("\n\n") if p.strip()]
    units: list[str] = []
    for para in paragraphs:
        units.extend(_split_long_block(para, chunk_size))

    chunks: list[str] = []
    current = ""
    for unit in units:
        candidate = f"{current}\n\n{unit}".strip() if current else unit
        if len(candidate) <= chunk_size:
            current = candidate
        else:
            if current:
                chunks.append(current)
                overlap_tail = current[-chunk_overlap:].strip() if chunk_overlap > 0 else ""
                if overlap_tail and " " in overlap_tail and len(overlap_tail) == chunk_overlap:
                    overlap_tail = overlap_tail.split(" ", 1)[1].strip()
                combined = f"{overlap_tail}\n{unit}".strip() if overlap_tail else unit
                current = combined if len(combined) <= chunk_size else unit
            else:
                current = unit

    if current:
        chunks.append(current)
    return chunks


def _format_page_range(start_p: int, end_p: int, start_printed: str, end_printed: str) -> str:
    pdf_label = f"Halaman PDF {start_p}" if start_p == end_p else f"Halaman PDF {start_p}-{end_p}"
    printed_parts = [p for p in (start_printed, end_printed) if p]
    if printed_parts:
        if len(set(printed_parts)) == 1:
            p_val = printed_parts[0]
            if p_val != str(start_p):
                return f"Halaman Buku {p_val} ({pdf_label})"
        else:
            return f"Halaman Buku {printed_parts[0]}-{printed_parts[-1]} ({pdf_label})"
    return pdf_label


def _format_segment_document(book_title: str, seg: TextSegment, chunk_body: str) -> str:
    """Menambahkan header metadata pada teks chunk agar mudah dipahami retriever & LLM."""
    page_label = _format_page_range(
        seg.start_page,
        seg.end_page,
        seg.start_printed_page,
        seg.end_printed_page,
    )
    return f"[Dokumen: {book_title} | Bab: {seg.bab} | {page_label}]\n{chunk_body}"


def _prepare_pdf_chunks(
    pdf_path: Path,
    *,
    book_title: str,
    chunk_size: int,
    chunk_overlap: int,
    doc_type: str = "pdf",
    log_label: str | None = None,
) -> tuple[list[PreparedChunk], str]:
    """Menghasilkan daftar chunk siap indeks dari dokumen PDF."""
    pages = extract_pdf_pages(pdf_path, log_label=log_label)
    segments = build_chapter_segments(pages)
    prepared: list[PreparedChunk] = []

    for seg in segments:
        seg_chunks = chunk_page_text(
            seg.text,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        )
        page_label = _format_page_range(
            seg.start_page,
            seg.end_page,
            seg.start_printed_page,
            seg.end_printed_page,
        )
        for chunk_body in seg_chunks:
            prepared.append(
                PreparedChunk(
                    text=_format_segment_document(book_title, seg, chunk_body),
                    bab=seg.bab,
                    page=seg.start_page,
                    page_end=seg.end_page,
                    printed_page=page_label,
                    doc_type=doc_type,
                )
            )
    return prepared, f"{len(pages)} halaman berteks"


# ---------------------------------------------------------------------------
# Ekstraksi Excel (.xlsx dan .xls) - Teroptimasi Ringkas & Pengelompokan Hierarki
# ---------------------------------------------------------------------------


def _format_excel_value(value: object) -> str:
    """Mengubah nilai sel Excel menjadi string bersih dan konsisten."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, dt.datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:g}"
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n+", " / ", text)
    return text.strip()


def _extract_xlsx_sheets(xlsx_path: Path) -> list[tuple[str, list[tuple[int, list[str]]]]]:
    """Membaca seluruh sheet dari berkas .xlsx beserta nomor barisnya."""
    sheets: list[tuple[str, list[tuple[int, list[str]]]]] = []
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows: list[tuple[int, list[str]]] = []
            for row_idx, raw_row in enumerate(ws.iter_rows(values_only=True), start=1):
                formatted = [_format_excel_value(val) for val in raw_row]
                while formatted and not formatted[-1]:
                    formatted.pop()
                if any(formatted):
                    rows.append((row_idx, formatted))
            if rows:
                sheets.append((sheet_name, rows))
    finally:
        wb.close()
    return sheets


def _extract_xls_sheets(xls_path: Path) -> list[tuple[str, list[tuple[int, list[str]]]]]:
    """Membaca seluruh sheet dari berkas .xls (Excel 97-2003) beserta nomor barisnya."""
    sheets: list[tuple[str, list[tuple[int, list[str]]]]] = []
    wb = xlrd.open_workbook(xls_path)
    try:
        for sheet in wb.sheets():
            rows: list[tuple[int, list[str]]] = []
            for row_idx in range(sheet.nrows):
                formatted: list[str] = []
                for col_idx in range(sheet.ncols):
                    cell = sheet.cell(row_idx, col_idx)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        val = xlrd.xldate_as_datetime(cell.value, wb.datemode)
                        formatted.append(_format_excel_value(val))
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        formatted.append("TRUE" if cell.value else "FALSE")
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        formatted.append("")
                    else:
                        formatted.append(_format_excel_value(cell.value))
                while formatted and not formatted[-1]:
                    formatted.pop()
                if any(formatted):
                    rows.append((row_idx + 1, formatted))
            if rows:
                sheets.append((sheet.name, rows))
    finally:
        wb.release_resources()
    return sheets


def _detect_excel_header(
    rows: list[tuple[int, list[str]]],
) -> tuple[list[str], list[str], list[tuple[int, list[str]]]]:
    """Memisahkan baris judul awal, baris header kolom, dan baris data pada satu sheet."""
    banners: list[str] = []
    header_idx = 0

    for idx, (_, cols) in enumerate(rows[:6]):
        non_empty_count = sum(1 for c in cols if c)
        if non_empty_count >= 2:
            header_idx = idx
            break

    for _, cols in rows[:header_idx]:
        joined = " ".join(c for c in cols if c).strip()
        if joined:
            banners.append(joined)

    _, raw_header = rows[header_idx]
    non_empty_header = sum(1 for c in raw_header if c)
    if non_empty_header >= 2:
        headers = [c if c else f"Kolom_{i + 1}" for i, c in enumerate(raw_header)]
        data_rows = rows[header_idx + 1 :]
        if not data_rows:
            data_rows = rows[header_idx:]
            headers = []
        return banners, headers, data_rows

    return banners, [], rows[header_idx:]


def _build_compact_excel_rows(
    data_rows: list[tuple[int, list[str]]],
    headers: list[str],
    max_line_len: int,
) -> list[tuple[int, int, str]]:
    """Memadatkan baris Excel:
    - Jika tabel klasifikasi memiliki kolom 'Kode Kualitas' & 'Nama Kualitas', seluruh kualitas
      dalam satu komoditas digabung menjadi baris ringkas (hemat ~95% chunk).
    - Jika tabel Excel biasa, baris diformat ringkas tanpa mengulang nama kolom di setiap baris.
    """
    norm_headers = [h.strip().lower() for h in headers]

    def _find_col(candidates: tuple[str, ...]) -> int | None:
        for cand in candidates:
            if cand in norm_headers:
                return norm_headers.index(cand)
        return None

    idx_k_kel = _find_col(("kode kelompok",))
    idx_k_sub = _find_col(("kode subkelompok",))
    idx_k_kls = _find_col(("kode kelas",))
    idx_k_kom = _find_col(("kode komoditas",))
    idx_n_kom = _find_col(("nama komoditas", "komoditas"))
    idx_k_kua = _find_col(("kode kualitas",))
    idx_n_kua = _find_col(("nama kualitas", "kualitas"))
    idx_level = _find_col(("level",))

    is_commodity_table = (
        idx_k_kom is not None
        and idx_n_kom is not None
        and idx_k_kua is not None
        and idx_n_kua is not None
    )

    if is_commodity_table:
        grouped: list[tuple[int, int, str]] = []
        current_key: tuple[str, ...] | None = None
        current_header_text = ""
        current_qualities: list[str] = []
        start_r = 0
        end_r = 0

        def _flush_commodity() -> None:
            if not current_header_text:
                return
            if current_qualities:
                qual_str = "; ".join(current_qualities)
                full_text = f"{current_header_text} | Kualitas: {qual_str}"
            else:
                full_text = current_header_text
            for part in _split_long_block(full_text, max_line_len):
                grouped.append((start_r, end_r, part))

        for row_num, cols in data_rows:
            def _val(idx: int | None) -> str:
                if idx is None or idx >= len(cols):
                    return ""
                return cols[idx].strip()

            k_kel = _val(idx_k_kel)
            k_sub = _val(idx_k_sub)
            k_kls = _val(idx_k_kls)
            k_kom = _val(idx_k_kom)
            n_kom = _val(idx_n_kom)
            k_kua = _val(idx_k_kua)
            n_kua = _val(idx_n_kua)
            lvl = _val(idx_level)

            code_parts = [p for p in (k_kel, k_sub, k_kls, k_kom) if p]
            full_code = ".".join(code_parts)
            key = (k_kel, k_sub, k_kls, k_kom, n_kom, lvl)

            if key != current_key:
                _flush_commodity()
                current_key = key
                start_r = row_num
                end_r = row_num
                lvl_tag = f" [{lvl}]" if lvl else ""
                current_header_text = f"{full_code} {n_kom}{lvl_tag}".strip()
                current_qualities = []
            else:
                end_r = row_num

            if k_kua or n_kua:
                if k_kua and n_kua:
                    current_qualities.append(f"{k_kua}:{n_kua}")
                else:
                    current_qualities.append(k_kua or n_kua)

        _flush_commodity()
        return grouped

    # Format ringkas untuk tabel Excel umum (tanpa mengulang nama kolom di setiap baris)
    compact_rows: list[tuple[int, int, str]] = []
    for row_num, cols in data_rows:
        trimmed = [c for c in cols if c]
        if not trimmed:
            continue
        line = f"B{row_num}: " + " | ".join(trimmed)
        for part in _split_long_block(line, max_line_len):
            compact_rows.append((row_num, row_num, part))
    return compact_rows


def _prepare_excel_chunks(
    excel_path: Path,
    *,
    book_title: str,
    chunk_size: int,
) -> tuple[list[PreparedChunk], str]:
    """Mengonversi seluruh sheet Excel menjadi chunk siap indeks yang ringkas dan padat."""
    ext = excel_path.suffix.lower()
    sheets = _extract_xlsx_sheets(excel_path) if ext == ".xlsx" else _extract_xls_sheets(excel_path)

    prepared: list[PreparedChunk] = []
    for sheet_name, rows in sheets:
        banners, headers, data_rows = _detect_excel_header(rows)
        if not data_rows:
            continue

        prefix_lines: list[str] = []
        if banners:
            prefix_lines.append("Judul: " + " — ".join(banners))
        if headers:
            prefix_lines.append("Kolom: " + " | ".join(headers))
        prefix_block = "\n".join(prefix_lines)

        max_item_len = max(300, chunk_size - len(prefix_block) - 140)
        compact_items = _build_compact_excel_rows(data_rows, headers, max_item_len)

        sheet_bab = f"Sheet: {sheet_name}"
        row_groups: list[list[tuple[int, int, str]]] = []
        current_group: list[tuple[int, int, str]] = []
        current_len = len(prefix_block) + 120

        for item in compact_items:
            item_len = len(item[2]) + 1
            if current_group and current_len + item_len > chunk_size:
                row_groups.append(current_group)
                current_group = []
                current_len = len(prefix_block) + 120
            current_group.append(item)
            current_len += item_len

        if current_group:
            row_groups.append(current_group)

        for group in row_groups:
            start_row = group[0][0]
            end_row = group[-1][1]
            row_label = (
                f"Sheet {sheet_name}, Baris {start_row}"
                if start_row == end_row
                else f"Sheet {sheet_name}, Baris {start_row}-{end_row}"
            )
            body = "\n".join(item[2] for item in group)
            full_body = f"{prefix_block}\n{body}".strip() if prefix_block else body
            doc_text = f"[Dokumen: {book_title} | {sheet_bab} | {row_label}]\n{full_body}"
            prepared.append(
                PreparedChunk(
                    text=doc_text,
                    bab=sheet_bab,
                    page=start_row,
                    page_end=end_row,
                    printed_page=row_label,
                    doc_type="excel",
                )
            )

    return prepared, f"{len(sheets)} sheet"


# ---------------------------------------------------------------------------
# Ekstraksi Word (.docx dan .doc)
# ---------------------------------------------------------------------------


def _extract_docx_table_text(table: Table) -> str:
    """Mengubah tabel Word menjadi format baris pipe yang mudah dibaca LLM."""
    lines: list[str] = []
    for row in table.rows:
        cells: list[str] = []
        prev_val: str | None = None
        for cell in row.cells:
            text = _clean_line(cell.text.replace("\n", " / "))
            if text == prev_val and prev_val != "":
                continue
            prev_val = text
            cells.append(text)
        if any(cells):
            lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


def _paragraph_has_page_break(paragraph: Paragraph) -> bool:
    """Mengecek apakah paragraf Word mengandung penanda pindah halaman XML."""
    xml_el = paragraph._element
    if xml_el.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}lastRenderedPageBreak"):
        return True
    for br in xml_el.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"):
        if br.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type") == "page":
            return True
    return False


def _prepare_docx_chunks(
    docx_path: Path,
    *,
    book_title: str,
    chunk_size: int,
    chunk_overlap: int,
) -> tuple[list[PreparedChunk], str]:
    """Mengekstrak paragraf dan tabel dari berkas .docx sesuai urutan dokumen."""
    document = docx.Document(docx_path)
    current_bab = "Bagian Awal / Pendahuluan"
    current_page = 1
    saw_page_breaks = False
    block_counter = 0

    @dataclass
    class _WordBlock:
        bab: str
        block_num: int
        page_num: int
        text: str

    blocks: list[_WordBlock] = []
    for child in document.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, document)
            if _paragraph_has_page_break(para):
                current_page += 1
                saw_page_breaks = True

            text = _clean_line(para.text)
            if not text:
                continue

            style_name = (para.style.name if para.style else "") or ""
            heading_match = CHAPTER_HEADING_RE.match(text)
            if heading_match and not DOT_LEADER_RE.search(text):
                prefix = heading_match.group(1).upper()
                title = (heading_match.group(2) or heading_match.group(3) or "").strip()
                current_bab = f"{prefix} - {title}" if title else prefix
            elif style_name.lower().startswith(("heading 1", "heading 2", "title")) and len(text) <= 120:
                current_bab = text

            block_counter += 1
            blocks.append(
                _WordBlock(
                    bab=current_bab,
                    block_num=block_counter,
                    page_num=current_page,
                    text=text,
                )
            )
        elif isinstance(child, CT_Tbl):
            tbl = Table(child, document)
            tbl_text = _extract_docx_table_text(tbl)
            if not tbl_text:
                continue
            block_counter += 1
            blocks.append(
                _WordBlock(
                    bab=current_bab,
                    block_num=block_counter,
                    page_num=current_page,
                    text=tbl_text,
                )
            )

    if not blocks:
        return [], "0 paragraf/tabel"

    @dataclass
    class _WordSegment:
        bab: str
        start_block: int
        end_block: int
        start_page: int
        end_page: int
        text: str

    segments: list[_WordSegment] = []
    for blk in blocks:
        if segments and segments[-1].bab == blk.bab:
            seg = segments[-1]
            seg.end_block = blk.block_num
            seg.end_page = blk.page_num
            seg.text = f"{seg.text}\n\n{blk.text}"
        else:
            segments.append(
                _WordSegment(
                    bab=blk.bab,
                    start_block=blk.block_num,
                    end_block=blk.block_num,
                    start_page=blk.page_num,
                    end_page=blk.page_num,
                    text=blk.text,
                )
            )

    prepared: list[PreparedChunk] = []
    for seg in segments:
        if saw_page_breaks:
            loc_label = (
                f"Halaman {seg.start_page}"
                if seg.start_page == seg.end_page
                else f"Halaman {seg.start_page}-{seg.end_page}"
            )
            loc_label += f" (Paragraf/Tabel {seg.start_block}-{seg.end_block})"
            start_loc, end_loc = seg.start_page, seg.end_page
        else:
            loc_label = (
                f"Paragraf/Tabel {seg.start_block}"
                if seg.start_block == seg.end_block
                else f"Paragraf/Tabel {seg.start_block}-{seg.end_block}"
            )
            start_loc, end_loc = seg.start_block, seg.end_block

        for chunk_body in chunk_page_text(
            seg.text,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        ):
            doc_text = f"[Dokumen: {book_title} | Bab/Bagian: {seg.bab} | {loc_label}]\n{chunk_body}"
            prepared.append(
                PreparedChunk(
                    text=doc_text,
                    bab=seg.bab,
                    page=start_loc,
                    page_end=end_loc,
                    printed_page=loc_label,
                    doc_type="word",
                )
            )

    summary = f"{block_counter} paragraf/tabel"
    if saw_page_breaks:
        summary += f", {current_page} halaman"
    return prepared, summary


def _convert_doc_with_word_com(doc_path: Path, out_pdf: Path) -> bool:
    """Mengonversi berkas .doc menjadi PDF via Microsoft Word COM di Windows."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False

    word = None
    word_doc = None
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            word.AutomationSecurity = 3
        except Exception:
            pass
        word_doc = word.Documents.Open(
            str(doc_path.resolve()),
            ReadOnly=True,
            AddToRecentFiles=False,
            ConfirmConversions=False,
        )
        word_doc.SaveAs2(str(out_pdf.resolve()), FileFormat=17)
        return out_pdf.exists() and out_pdf.stat().st_size > 0
    except Exception as exc:
        logger.debug("Konversi Word COM gagal untuk %s: %s", doc_path.name, exc)
        return False
    finally:
        if word_doc is not None:
            try:
                word_doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _convert_doc_with_libreoffice(doc_path: Path, out_dir: Path) -> Path | None:
    """Mengonversi berkas .doc menjadi PDF via LibreOffice headless jika tersedia."""
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    soffice_bin = next((c for c in candidates if c and Path(c).exists()), None)
    if not soffice_bin:
        return None

    try:
        proc = subprocess.run(
            [
                soffice_bin,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(out_dir),
                str(doc_path.resolve()),
            ],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
        converted = out_dir / f"{doc_path.stem}.pdf"
        if proc.returncode == 0 and converted.exists() and converted.stat().st_size > 0:
            return converted
    except Exception as exc:
        logger.debug("Konversi LibreOffice gagal untuk %s: %s", doc_path.name, exc)
    return None


def _extract_doc_with_antiword(doc_path: Path) -> str | None:
    """Fallback membaca berkas .doc menggunakan CLI antiword jika tersedia."""
    antiword_bin = shutil.which("antiword")
    if not antiword_bin:
        return None
    try:
        proc = subprocess.run(
            [antiword_bin, "-w", "0", str(doc_path.resolve())],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
            check=False,
        )
        if proc.returncode == 0 and proc.stdout.strip():
            return proc.stdout
    except Exception as exc:
        logger.debug("Ekstraksi antiword gagal untuk %s: %s", doc_path.name, exc)
    return None


def _prepare_doc_chunks(
    doc_path: Path,
    *,
    book_title: str,
    chunk_size: int,
    chunk_overlap: int,
) -> tuple[list[PreparedChunk], str]:
    """Mengekstrak berkas .doc (legacy Word 97-2003 atau .docx ber-ekstensi .doc)."""
    header = doc_path.read_bytes()[:8]
    if header.startswith(b"PK\x03\x04"):
        return _prepare_docx_chunks(
            doc_path,
            book_title=book_title,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        )

    with tempfile.TemporaryDirectory(prefix="bps_doc_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        tmp_pdf = tmp_path / f"{doc_path.stem}.pdf"

        if _convert_doc_with_word_com(doc_path, tmp_pdf):
            return _prepare_pdf_chunks(
                tmp_pdf,
                book_title=book_title,
                chunk_size=chunk_size,
                chunk_overlap=chunk_overlap,
                doc_type="word",
                log_label=doc_path.name,
            )

        lo_pdf = _convert_doc_with_libreoffice(doc_path, tmp_path)
        if lo_pdf is not None:
            return _prepare_pdf_chunks(
                lo_pdf,
                book_title=book_title,
                chunk_size=chunk_size,
                chunk_overlap=chunk_overlap,
                doc_type="word",
                log_label=doc_path.name,
            )

    raw_text = _extract_doc_with_antiword(doc_path)
    if raw_text is not None:
        cleaned = _clean_page_text(raw_text)
        prepared: list[PreparedChunk] = []
        for idx, body in enumerate(
            chunk_page_text(cleaned, chunk_size=chunk_size, chunk_overlap=chunk_overlap),
            start=1,
        ):
            prepared.append(
                PreparedChunk(
                    text=f"[Dokumen: {book_title} | Bagian {idx}]\n{body}",
                    bab="Dokumen Word (.doc)",
                    page=idx,
                    page_end=idx,
                    printed_page=f"Bagian {idx}",
                    doc_type="word",
                )
            )
        return prepared, f"{len(prepared)} bagian (antiword)"

    raise RuntimeError(
        f"Gagal mengekstrak berkas '{doc_path.name}'. Pastikan Microsoft Word atau LibreOffice "
        "terpasang untuk membaca format legacy .doc, atau simpan ulang berkas sebagai .docx / .pdf."
    )


def extract_document_chunks(
    file_path: Path,
    *,
    chunk_size: int,
    chunk_overlap: int,
) -> tuple[list[PreparedChunk], str]:
    """Dispatcher ekstraksi dokumen berdasarkan ekstensi file (.pdf, .xlsx, .xls, .docx, .doc)."""
    ext = file_path.suffix.lower()
    book_title = file_path.stem

    if ext == ".pdf":
        return _prepare_pdf_chunks(
            file_path,
            book_title=book_title,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        )
    if ext in {".xlsx", ".xls"}:
        return _prepare_excel_chunks(
            file_path,
            book_title=book_title,
            chunk_size=chunk_size,
        )
    if ext == ".docx":
        return _prepare_docx_chunks(
            file_path,
            book_title=book_title,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        )
    if ext == ".doc":
        return _prepare_doc_chunks(
            file_path,
            book_title=book_title,
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap,
        )
    raise ValueError(f"Format berkas tidak didukung: {file_path.name}")


# ---------------------------------------------------------------------------
# Utilitas ChromaDB & Pipeline Ingestion
# ---------------------------------------------------------------------------


def _batched(items: list, batch_size: int) -> Iterable[list]:
    for idx in range(0, len(items), batch_size):
        yield items[idx : idx + batch_size]


@dataclass
class IndexedFileState:
    """Status chunk yang sudah tersimpan di ChromaDB untuk satu dokumen sumber."""

    hashes: set[str]
    doc_ids: set[str]
    expected_counts: set[int]


def _get_indexed_file_states(collection) -> dict[str, IndexedFileState]:
    """Membaca hash SHA-256, ID chunk, dan total chunk target per dokumen di ChromaDB."""
    existing: dict[str, IndexedFileState] = {}
    total = collection.count()
    if total == 0:
        return existing

    page_size = 1000
    for offset in range(0, total, page_size):
        batch = collection.get(
            limit=page_size,
            offset=offset,
            include=["metadatas"],
        )
        batch_ids = batch.get("ids") or []
        batch_metas = batch.get("metadatas") or []
        for doc_id, meta in zip(batch_ids, batch_metas):
            if not meta:
                continue
            source = str(meta.get("source", ""))
            if not source:
                continue
            state = existing.setdefault(
                source,
                IndexedFileState(hashes=set(), doc_ids=set(), expected_counts=set()),
            )
            state.hashes.add(str(meta.get("file_hash", "")))
            state.doc_ids.add(str(doc_id))
            exp = meta.get("expected_chunks")
            if isinstance(exp, int) and exp > 0:
                state.expected_counts.add(exp)
    return existing


def _discover_source_files(dokumen_dir: Path) -> list[Path]:
    """Menemukan seluruh dokumen sumber dan memprioritaskan Excel agar diproses lebih dulu."""
    files: list[Path] = []
    for path in sorted(dokumen_dir.rglob("*")):
        if not path.is_file():
            continue
        if path.name.startswith(("~$", ".")):
            continue
        if path.suffix.lower() in SUPPORTED_EXTENSIONS:
            files.append(path)
    # Prioritaskan file Excel (.xlsx/.xls) di urutan paling atas, lalu urutkan ukuran terkecil
    files.sort(key=lambda p: (0 if p.suffix.lower() in {".xlsx", ".xls"} else 1, p.stat().st_size))
    return files


def ingest_documents(*, rebuild: bool = False) -> None:
    """Memproses seluruh dokumen (PDF, Excel, Word) di ./dokumen ke ChromaDB lokal."""
    settings = load_settings(require_telegram_token=False)
    if not settings.dokumen_dir.exists():
        raise FileNotFoundError(
            f"Folder dokumen tidak ditemukan: {settings.dokumen_dir.resolve()}"
        )

    source_files = _discover_source_files(settings.dokumen_dir)
    if not source_files:
        logger.warning(
            "Tidak ada dokumen didukung (%s) ditemukan di %s",
            ", ".join(sorted(SUPPORTED_EXTENSIONS)),
            settings.dokumen_dir.resolve(),
        )
        return

    chroma_client = get_chroma_client(settings.chroma_db_dir)
    if rebuild:
        try:
            chroma_client.delete_collection(settings.collection_name)
            logger.info("Koleksi lama '%s' dihapus untuk rebuild penuh.", settings.collection_name)
        except Exception:
            pass

    collection = get_or_create_collection(
        chroma_client,
        settings.collection_name,
        embedding_model=settings.embedding_model,
    )

    stored_model = (collection.metadata or {}).get("embedding_model")
    if stored_model and stored_model != settings.embedding_model and collection.count() > 0:
        logger.warning(
            "Model embedding berubah (%s -> %s). Melakukan rebuild koleksi otomatis...",
            stored_model,
            settings.embedding_model,
        )
        chroma_client.delete_collection(settings.collection_name)
        collection = get_or_create_collection(
            chroma_client,
            settings.collection_name,
            embedding_model=settings.embedding_model,
        )

    indexed_states = _get_indexed_file_states(collection)
    file_entries = [
        (path, path.relative_to(settings.dokumen_dir).as_posix()) for path in source_files
    ]
    current_sources = {source_key for _, source_key in file_entries}

    for stale_source in sorted(set(indexed_states.keys()) - current_sources):
        logger.info("Menghapus indeks dokumen yang sudah dihapus: %s", stale_source)
        collection.delete(where={"source": stale_source})

    genai_client = create_genai_client(settings.gemini_api_key)
    total_chunks_added = 0

    for file_path, source_key in file_entries:
        file_hash = compute_file_sha256(file_path)
        state = indexed_states.get(source_key)

        is_complete = (
            state is not None
            and state.hashes == {file_hash}
            and len(state.expected_counts) == 1
            and len(state.doc_ids) == next(iter(state.expected_counts))
        )
        if is_complete:
            logger.info(
                "Melewati (sudah lengkap %d chunk): %s",
                len(state.doc_ids),
                source_key,
            )
            continue

        existing_ids_to_skip: set[str] = set()
        if state is not None:
            can_resume = (
                state.hashes == {file_hash}
                and len(state.expected_counts) == 1
                and len(state.doc_ids) < next(iter(state.expected_counts))
            )
            if can_resume:
                existing_ids_to_skip = state.doc_ids
                logger.info(
                    "Melanjutkan indeks yang sempat terhenti (%d/%d chunk tersimpan): %s",
                    len(state.doc_ids),
                    next(iter(state.expected_counts)),
                    source_key,
                )
            else:
                logger.info(
                    "Dokumen baru/diperbarui/indeks lama tidak lengkap (%d chunk), menghapus indeks lama: %s",
                    len(state.doc_ids),
                    source_key,
                )
                collection.delete(where={"source": source_key})

        logger.info("Mengekstrak (%s): %s", file_path.suffix.lower().lstrip("."), source_key)
        prepared_chunks, summary_label = extract_document_chunks(
            file_path,
            chunk_size=settings.chunk_size,
            chunk_overlap=settings.chunk_overlap,
        )

        if not prepared_chunks:
            logger.warning("Tidak ada teks yang dapat diekstrak dari %s", source_key)
            continue

        book_title = file_path.stem
        source_slug = hashlib.sha1(source_key.encode("utf-8")).hexdigest()[:8]
        expected_total = len(prepared_chunks)

        docs: list[str] = []
        metadatas: list[dict[str, str | int]] = []
        ids: list[str] = []

        for chunk_counter, item in enumerate(prepared_chunks, start=1):
            doc_id = f"{source_slug}_{file_hash[:12]}_p{item.page}_c{chunk_counter}"
            if doc_id in existing_ids_to_skip:
                continue
            docs.append(item.text)
            metadatas.append(
                {
                    "source": source_key,
                    "book_title": book_title,
                    "doc_type": item.doc_type,
                    "bab": item.bab,
                    "page": item.page,
                    "page_end": item.page_end,
                    "printed_page": item.printed_page,
                    "chunk_index": chunk_counter,
                    "expected_chunks": expected_total,
                    "file_hash": file_hash,
                }
            )
            ids.append(doc_id)

        if not docs:
            logger.info("Semua %d chunk sudah tersimpan untuk %s", expected_total, source_key)
            continue

        logger.info(
            "Menghasilkan embedding untuk %s (%s, %d chunk baru dari total %d chunk)...",
            source_key,
            summary_label,
            len(docs),
            expected_total,
        )
        file_added = 0
        for doc_batch, meta_batch, id_batch in zip(
            _batched(docs, MAX_EMBED_BATCH_SIZE),
            _batched(metadatas, MAX_EMBED_BATCH_SIZE),
            _batched(ids, MAX_EMBED_BATCH_SIZE),
        ):
            while True:
                try:
                    embeddings = embed_texts(
                        genai_client,
                        doc_batch,
                        model=settings.embedding_model,
                        task_type="RETRIEVAL_DOCUMENT",
                        inter_batch_delay=10.0,
                    )
                    break
                except Exception as exc:
                    if "429" in str(exc) or "RESOURCE_EXHAUSTED" in str(exc):
                        logger.warning(
                            "Kuota per menit penuh (429). Istirahat 65 detik lalu lanjut otomatis..."
                        )
                        time.sleep(65)
                    else:
                        raise

            collection.add(
                ids=id_batch,
                documents=doc_batch,
                metadatas=meta_batch,
                embeddings=embeddings,
            )
            file_added += len(doc_batch)
            logger.info(
                "  Tersimpan %d/%d chunk (%d/%d total file) untuk %s",
                file_added,
                len(docs),
                len(existing_ids_to_skip) + file_added,
                expected_total,
                source_key,
            )
            time.sleep(10.0)

        total_chunks_added += file_added

    logger.info(
        "Ingestion selesai. Chunk baru ditambahkan: %d | Total chunk di ChromaDB: %d",
        total_chunks_added,
        collection.count(),
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Proses ulang dokumen pedoman BPS (PDF, Excel, Word) ke ChromaDB lokal."
    )
    parser.add_argument(
        "--rebuild",
        action="store_true",
        help="Hapus seluruh indeks ChromaDB yang ada lalu bangun ulang dari awal.",
    )
    args = parser.parse_args()
    ingest_documents(rebuild=args.rebuild)


if __name__ == "__main__":
    main()

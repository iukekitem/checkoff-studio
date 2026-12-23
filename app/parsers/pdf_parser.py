from __future__ import annotations

import io
import re
import time
import uuid
from typing import Optional

import pymupdf
from app.parsers.ocr import ocr_pdf_page
from docx import Document as DocxDocument

from app.models import (
    CheckoffChapter,
    CheckoffClause,
    CheckoffDocument,
    CheckoffItem,
    CheckoffMetadata,
    CheckoffSection,
    ParseStats,
)

# Regex patterns for hierarchical Technical Standards (Chapter / Appendix / X.Y / X.Y.Z)
RE_STD_CODE = re.compile(r"^[A-Z]{2,6}-\d+", re.IGNORECASE)
RE_STD_CHAPTER = re.compile(r"^(Chapter\s+\d+)\s*[:–-]?\s+(.+)$", re.IGNORECASE)
RE_STD_APPENDIX = re.compile(r"^(Appendix\s+[A-Z])\s*[:–-]?\s+(.+)$", re.IGNORECASE)
RE_STD_GLOSSARY = re.compile(r"^Glossary(?:\s+of\s+Key\s+Terms)?\s*$", re.IGNORECASE)
RE_STD_SECTION = re.compile(r"^((?:\d+|[A-Z])\.\d+)\s+([A-Z“\"‘'(][^\n]+)$")
RE_STD_CLAUSE = re.compile(r"^((?:\d+|[A-Z])\.\d+\.\d+(?:\.\d+)?)\s+([A-Z“\"‘'(][^\n]+)$")

# Standalone label lines (in case PDF splits number/bullet onto its own line)
RE_BARE_LABEL = re.compile(
    r"^(?:(?:\d+|[A-Z])\.\d+(?:\.\d+){0,2}|[a-z]\)|x{0,2}(?:ix|iv|v?i{0,3})\.)$",
    re.IGNORECASE,
)

# List item patterns (note: allow optional space after roman dot when followed by uppercase, e.g. "viii.Deposit")
RE_LETTER_ITEM = re.compile(r"^([a-z])\)\s+(.+)$")
RE_ROMAN_ITEM = re.compile(
    r"^(x{0,2}(?:ix|iv|v?i{0,3}))\.(?:\s+|(?=[A-Z]))(.+)$", re.IGNORECASE
)
RE_BULLET_ITEM = re.compile(r"^[•●▪–-]\s+(.+)$")
RE_NOTE_LINE = re.compile(r"^NOTES?(?:\s+\d+)?\s*:\s*(.+)$", re.IGNORECASE)
RE_TOC_DOTS = re.compile(r"(?:\.\s*){3,}\d+\s*$")

# Law / Ordinance patterns (EN / PT / ES)
RE_LAW_CHAPTER = re.compile(
    r"^((?:CAP[IÍ]TULO|T[IÍ]TULO|SE[CÇ][AÃ]O|SECCI[OÓ]N|CHAPTER|TITLE|PART)\s+[IVXLCDM\d]+)\s*[-–:.]?\s*(.*)$",
    re.IGNORECASE,
)
RE_LAW_ARTICLE = re.compile(
    r"^((?:Art\.|Artigo|Art[ií]culo|Article|Section|Sec\.)\s*\d+[º°o]?(?:-[A-Z])?)\s*[-–.]?\s*(.*)$",
    re.IGNORECASE,
)
RE_LAW_PARAGRAPH = re.compile(
    r"^(§\s*\d+[º°o]?|Par[aá]grafo\s+[uú]nico)\s*[-–.]?\s*(.*)$",
    re.IGNORECASE,
)
RE_LAW_INCISO = re.compile(r"^([IVXLCDM]+)\s*[-–.)]\s+(.+)$")

NORMATIVE_KEYWORDS = re.compile(
    r"\b(shall|must|required|prohibited|may not|cannot|not permitted|dever[aá]|deber[aá]|obrigat[oó]ri|proibid|vedad)\b",
    re.IGNORECASE,
)


def _new_id() -> str:
    return uuid.uuid4().hex[:10]


def _is_heading_title(title: str) -> bool:
    """Distinguish genuine section/clause headings from body prose that starts with a number."""
    t = title.strip()
    if not t or len(t) > 130:
        return False
    if t.endswith((".", ";", ",")):
        return False
    return True


def _reconstruct_visual_lines(page: pymupdf.Page) -> list[tuple[str, bool]]:
    """
    Reconstruct visual horizontal lines from PyMuPDF spans by grouping spans
    with matching vertical centers (y_mid within 3.5 pt) and sorting left-to-right.
    This fixes Word-exported PDFs where tab-separated labels ('2.2', '2.2.1', 'a)', 'i.')
    are emitted as separate blocks/lines from their text.

    Returns a list of (line_text, is_new_paragraph_gap).
    """
    height = page.rect.height
    page_dict = page.get_text("dict")

    # Collect all non-empty spans with their coordinates
    spans_data: list[tuple[float, float, float, float, str]] = []
    for block in page_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                txt = span.get("text", "")
                if not txt or not txt.strip():
                    continue
                x0, y0, x1, y1 = span.get("bbox", [0.0, 0.0, 0.0, 0.0])
                spans_data.append((x0, y0, x1, y1, txt))

    if not spans_data:
        return []

    # Group spans into visual rows by vertical midpoint
    spans_data.sort(key=lambda s: ((s[1] + s[3]) / 2.0, s[0]))
    rows: list[list[tuple[float, float, float, float, str]]] = []
    row_ymids: list[float] = []

    for sp in spans_data:
        ymid = (sp[1] + sp[3]) / 2.0
        if rows and abs(ymid - row_ymids[-1]) <= 3.5:
            rows[-1].append(sp)
            # Update running average ymid
            row_ymids[-1] = sum((s[1] + s[3]) / 2.0 for s in rows[-1]) / len(rows[-1])
        else:
            rows.append([sp])
            row_ymids.append(ymid)

    visual_lines: list[tuple[str, bool]] = []
    prev_y1: Optional[float] = None
    prev_h: float = 11.0

    for row in rows:
        row.sort(key=lambda s: s[0])
        y0 = min(s[1] for s in row)
        y1 = max(s[3] for s in row)
        row_h = max(6.0, y1 - y0)

        # Join spans left-to-right, inserting space when horizontal gap > 1.5 pt
        parts: list[str] = []
        last_x1: Optional[float] = None
        for x0, _sy0, x1, _sy1, txt in row:
            if last_x1 is not None and (x0 - last_x1) > 1.5:
                if parts and not parts[-1].endswith(" ") and not txt.startswith(" "):
                    parts.append(" ")
            parts.append(txt)
            last_x1 = max(last_x1 or x1, x1)

        text = re.sub(r"\s+", " ", "".join(parts)).strip()
        if not text:
            continue

        # Strip repeating running headers (top 8.5%)
        if y0 < height * 0.085:
            upper = text.upper()
            if (
                text.isdigit()
                or re.match(r"^[A-Z]{2,6}-\d+\s*[–-]", text, re.IGNORECASE)
                or re.match(r"^VERSION\s+\d+", upper)
                or (re.search(r"[A-Z]{2,6}-\d+", upper) and re.search(r"VERSION\s+\d+", upper))
            ):
                continue

        # Strip repeating bottom banners & copyright footers (bottom 14%)
        if y1 > height * 0.86:
            upper = text.upper()
            if (
                "COPYRIGHT" in upper
                or "ALL RIGHTS RESERVED" in upper
                or "WWW." in upper
                or text.isdigit()
            ):
                continue

        is_para_gap = prev_y1 is not None and (y0 - prev_y1) > max(prev_h * 0.9, 9.0)
        visual_lines.append((text, is_para_gap))
        prev_y1 = y1
        prev_h = row_h

    return visual_lines


def _merge_bare_labels(lines: list[tuple[str, bool]]) -> list[tuple[str, bool]]:
    """Merge standalone label lines (e.g., '2.2.1' or 'a)') with the immediately following line."""
    merged: list[tuple[str, bool]] = []
    i = 0
    while i < len(lines):
        text, is_gap = lines[i]
        if RE_BARE_LABEL.match(text) and i + 1 < len(lines):
            next_text, _ = lines[i + 1]
            merged.append((f"{text} {next_text}", is_gap))
            i += 2
        else:
            merged.append((text, is_gap))
            i += 1
    return merged


def _extract_lines_from_pdf(file_bytes: bytes) -> tuple[list[tuple[str, bool]], int, dict[str, str]]:
    """Extract visually reconstructed lines from PDF, stripping repeating headers, footers, and TOC pages."""
    doc = pymupdf.open(stream=file_bytes, filetype="pdf")
    total_pages = len(doc)
    meta_hints: dict[str, str] = {}

    # Peek page 1 for title / version metadata
    if total_pages > 0:
        p1_text = doc[0].get_text("text")
        for line in p1_text.splitlines():
            clean = line.strip()
            if not clean:
                continue
            if RE_STD_CODE.match(clean) and "standard_code" not in meta_hints:
                meta_hints["standard_code"] = clean.rstrip(":")
            elif re.match(r"^Version\s*:", clean, re.IGNORECASE):
                meta_hints["version"] = clean
            elif re.match(r"^Standards\s+for\s+", clean, re.IGNORECASE):
                meta_hints["subtitle"] = clean

    all_lines: list[tuple[str, bool]] = []
    in_toc = False
    ocr_pages_used = 0

    for page_idx in range(total_pages):
        page = doc[page_idx]
        page_lines = _merge_bare_labels(_reconstruct_visual_lines(page))

        # Automatic $0 cross-platform OCR fallback for scanned / image-only PDF pages
        if len(page_lines) < 3 and len(page.get_images()) > 0:
            try:
                ocr_lines = _merge_bare_labels(ocr_pdf_page(page))
                if len(ocr_lines) > len(page_lines):
                    page_lines = ocr_lines
                    ocr_pages_used += 1
            except Exception as exc:
                print(f"[OCR] Page {page_idx + 1} fallback failed: {exc}")

        if not page_lines:
            continue

        plain_lines = [ln for ln, _ in page_lines]

        # Detect and skip Table of Contents pages (including multi-page TOC continuations)
        toc_hits = sum(1 for ln in plain_lines if RE_TOC_DOTS.search(ln))
        starts_toc = plain_lines[0].lower() in ("table of contents", "contents")
        if starts_toc or toc_hits >= 3:
            in_toc = True
            continue
        if in_toc and toc_hits >= 1 and len(plain_lines) <= 45:
            continue
        in_toc = False

        # Skip cover / "About This Standard" pages before the first Chapter/Article
        if page_idx < 4 and not all_lines:
            joined = "\n".join(plain_lines)
            has_structure = any(
                RE_STD_CHAPTER.match(ln)
                or RE_STD_SECTION.match(ln)
                or RE_LAW_CHAPTER.match(ln)
                or RE_LAW_ARTICLE.match(ln)
                for ln in plain_lines
            )
            if not has_structure and any(
                k in joined.upper()
                for k in ("ABOUT THIS STANDARD", "REVISION DATE", "STANDARD SERIES", "TABLE OF CONTENTS")
            ):
                continue

        all_lines.extend(page_lines)

    if ocr_pages_used > 0:
        meta_hints["ocr_pages"] = str(ocr_pages_used)

    doc.close()
    return all_lines, total_pages, meta_hints


def _int_to_roman(n: int) -> str:
    vals = [
        (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
        (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i"),
    ]
    out = []
    for v, sym in vals:
        while n >= v:
            out.append(sym)
            n -= v
    return "".join(out) or "i"


def _int_to_letter(n: int) -> str:
    if n <= 0:
        return "a"
    out = []
    while n > 0:
        n -= 1
        out.append(chr(ord("a") + (n % 26)))
        n //= 26
    return "".join(reversed(out))


def _load_docx_numbering_formats(doc: DocxDocument) -> dict[tuple[str, str], tuple[str, str]]:
    """Build a (numId, ilvl) -> (numFmt, lvlText) map from word/numbering.xml."""
    fmt_map: dict[tuple[str, str], tuple[str, str]] = {}
    try:
        numbering_part = doc.part.numbering_part
    except Exception:
        return fmt_map
    if numbering_part is None:
        return fmt_map

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    root = numbering_part.element
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    abstract_fmts: dict[str, dict[str, tuple[str, str]]] = {}
    for abs_el in root.findall("w:abstractNum", ns):
        abs_id = abs_el.get(f"{w_ns}abstractNumId")
        if not abs_id:
            continue
        lvl_map: dict[str, tuple[str, str]] = {}
        for lvl_el in abs_el.findall("w:lvl", ns):
            ilvl = lvl_el.get(f"{w_ns}ilvl", "0")
            nf_el = lvl_el.find("w:numFmt", ns)
            lt_el = lvl_el.find("w:lvlText", ns)
            nf = nf_el.get(f"{w_ns}val", "") if nf_el is not None else ""
            lt = lt_el.get(f"{w_ns}val", "") if lt_el is not None else ""
            lvl_map[ilvl] = (nf, lt)
        abstract_fmts[abs_id] = lvl_map

    for num_el in root.findall("w:num", ns):
        num_id = num_el.get(f"{w_ns}numId")
        abs_ref = num_el.find("w:abstractNumId", ns)
        if not num_id or abs_ref is None:
            continue
        abs_id = abs_ref.get(f"{w_ns}val")
        for ilvl, pair in abstract_fmts.get(abs_id or "", {}).items():
            fmt_map[(num_id, ilvl)] = pair

    return fmt_map


def _get_paragraph_numpr(p) -> tuple[Optional[str], Optional[str]]:
    """Return (numId, ilvl) from paragraph XML or its style XML."""
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    def _extract_from_ppr(ppr) -> tuple[Optional[str], Optional[str]]:
        if ppr is None:
            return None, None
        num_pr = ppr.find("w:numPr", ns)
        if num_pr is None:
            return None, None
        num_id_el = num_pr.find("w:numId", ns)
        ilvl_el = num_pr.find("w:ilvl", ns)
        num_id = num_id_el.get(f"{w_ns}val") if num_id_el is not None else None
        ilvl = ilvl_el.get(f"{w_ns}val") if ilvl_el is not None else "0"
        return num_id, ilvl

    num_id, ilvl = _extract_from_ppr(p._p.find("w:pPr", ns))
    if num_id and num_id != "0":
        return num_id, ilvl

    # Fallback to style's pPr
    try:
        style_el = p.style.element if p.style is not None else None
        if style_el is not None:
            s_num_id, s_ilvl = _extract_from_ppr(style_el.find("w:pPr", ns))
            if s_num_id and s_num_id != "0":
                return s_num_id, s_ilvl
    except Exception:
        pass

    return None, None


def _get_outline_level(p) -> Optional[int]:
    """Return Word outline level (0=Chapter/App, 1=Section, 2+=Clause) from paragraph or style XML."""
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    def _from_ppr(ppr) -> Optional[int]:
        if ppr is None:
            return None
        ol = ppr.find("w:outlineLvl", ns)
        if ol is not None:
            val = ol.get(f"{w_ns}val")
            if val is not None and val.isdigit():
                return int(val)
        return None

    lvl = _from_ppr(p._p.find("w:pPr", ns))
    if lvl is not None:
        return lvl

    # Walk style inheritance chain (base_style)
    try:
        st = p.style
        seen = set()
        while st is not None and st.name not in seen:
            seen.add(st.name)
            sl = (st.name or "").strip().lower()
            m_hd = re.search(r"heading\s*(\d+)", sl)
            if m_hd:
                return int(m_hd.group(1)) - 1
            if st.element is not None:
                lvl = _from_ppr(st.element.find("w:pPr", ns))
                if lvl is not None:
                    return lvl
            st = st.base_style
    except Exception:
        pass
    return None


def _is_bold_heading_paragraph(p, text: str) -> bool:
    """Detect short, fully-bold standalone heading paragraphs (e.g., custom Appendix clause titles)."""
    if not _is_heading_title(text) or text.endswith(":"):
        return False
    if RE_NOTE_LINE.match(text) or RE_LETTER_ITEM.match(text) or RE_ROMAN_ITEM.match(text):
        return False
    non_empty_runs = [r for r in p.runs if r.text and r.text.strip()]
    if not non_empty_runs:
        return False
    # Check if all runs are explicitly bold (or inherit bold from a custom heading/appendix style)
    if all(r.bold is True for r in non_empty_runs):
        return True
    try:
        st_bold = p.style.font.bold if (p.style and p.style.font) else None
        if st_bold is True and all(r.bold is not False for r in non_empty_runs):
            return True
    except Exception:
        pass
    return False


def _extract_lines_from_docx(file_bytes: bytes) -> tuple[list[tuple[str, bool]], int, dict[str, str]]:
    """
    Extract structured lines from a .docx file, reconstructing Word's automatic
    heading numbering (2.1, 2.2.1, A.2.3) and list numbering (a), b), i., ii.).
    """
    doc = DocxDocument(io.BytesIO(file_bytes))
    num_fmts = _load_docx_numbering_formats(doc)
    meta_hints: dict[str, str] = {}

    lines: list[tuple[str, bool]] = []
    chapter_prefix: Optional[str] = None
    chapter_counter = 0
    appendix_counter = 0
    sec_counter = 0
    clause_counter = 0
    letter_counter = 0
    roman_counter = 0
    started_body = False

    for p in doc.paragraphs:
        text = re.sub(r"\s+", " ", p.text).strip()
        if not text:
            continue

        style_name = (p.style.name if p.style else "").strip()
        style_lower = style_name.lower()

        # Capture title / version hints from front matter
        if not started_body:
            if RE_STD_CODE.match(text) and "standard_code" not in meta_hints:
                meta_hints["standard_code"] = text.rstrip(":")
            elif re.match(r"^Version\s*:", text, re.IGNORECASE):
                meta_hints["version"] = text
            elif re.match(r"^Standards\s+for\s+", text, re.IGNORECASE):
                meta_hints["subtitle"] = text

        # Skip Word TOC styles and dot-leader TOC lines
        if style_lower.startswith("toc") or RE_TOC_DOTS.search(text):
            continue
        if text.lower() in ("table of contents", "contents") and not started_body:
            continue

        # Detect Chapter / Appendix / Glossary boundaries
        m_ch = RE_STD_CHAPTER.match(text)
        m_app = RE_STD_APPENDIX.match(text)
        if m_ch:
            started_body = True
            num_m = re.search(r"\d+", m_ch.group(1))
            chapter_prefix = num_m.group(0) if num_m else "1"
            if chapter_prefix.isdigit():
                chapter_counter = int(chapter_prefix)
            sec_counter = 0
            clause_counter = 0
            letter_counter = 0
            roman_counter = 0
            lines.append((f"{m_ch.group(1).strip()}: {m_ch.group(2).strip()}", True))
            continue

        if m_app:
            started_body = True
            let_m = re.search(r"[A-Z]$", m_app.group(1).strip(), re.IGNORECASE)
            chapter_prefix = let_m.group(0).upper() if let_m else "A"
            appendix_counter = max(appendix_counter, ord(chapter_prefix) - ord("A") + 1)
            sec_counter = 0
            clause_counter = 0
            letter_counter = 0
            roman_counter = 0
            lines.append((f"{m_app.group(1).strip()}: {m_app.group(2).strip()}", True))
            continue

        if RE_STD_GLOSSARY.match(text):
            started_body = True
            lines.append((text, True))
            continue

        outline_lvl = _get_outline_level(p)
        num_id, ilvl = _get_paragraph_numpr(p)
        num_fmt, lvl_text = num_fmts.get((num_id or "", ilvl or "0"), ("", ""))
        placeholder_count = lvl_text.count("%")

        # Skip cover / "About This Standard" front matter before first Chapter/Heading
        if not started_body:
            if outline_lvl in (0, 1, 2) and not any(
                k in text.lower() for k in ("about this standard", "table of contents", "contents")
            ):
                started_body = True
            elif RE_LAW_CHAPTER.match(text) or RE_LAW_ARTICLE.match(text):
                started_body = True
            else:
                continue

        # Heading 1 / outlineLvl 0 -> Auto-numbered Chapter or Appendix
        if outline_lvl == 0:
            if any(k in text.lower() for k in ("about this standard", "table of contents")):
                continue
            is_appendix = (
                "appendix" in style_lower
                or "appendix" in lvl_text.lower()
                or num_fmt == "upperLetter"
            )
            if is_appendix:
                appendix_counter += 1
                chapter_prefix = chr(ord("A") + appendix_counter - 1)
                lines.append((f"Appendix {chapter_prefix}: {text}", True))
            else:
                chapter_counter += 1
                chapter_prefix = str(chapter_counter)
                lines.append((f"Chapter {chapter_prefix}: {text}", True))
            sec_counter = 0
            clause_counter = 0
            letter_counter = 0
            roman_counter = 0
            continue

        # Section heading: outlineLvl == 1 OR 2-level numbering pattern (e.g., "%1.%2" / "%4.%5")
        is_section_heading = (
            outline_lvl == 1
            or (placeholder_count == 2 and _is_heading_title(text))
            or bool(RE_STD_SECTION.match(text) and _is_heading_title(RE_STD_SECTION.match(text).group(2)))  # type: ignore[union-attr]
        )
        if is_section_heading and not RE_STD_CLAUSE.match(text):
            if RE_STD_SECTION.match(text):
                sec_id = RE_STD_SECTION.match(text).group(1)  # type: ignore[union-attr]
                parts = sec_id.split(".")
                if len(parts) == 2 and parts[1].isdigit():
                    sec_counter = int(parts[1])
                lines.append((text, True))
            else:
                sec_counter += 1
                prefix = chapter_prefix or "1"
                lines.append((f"{prefix}.{sec_counter} {text}", True))
            clause_counter = 0
            letter_counter = 0
            roman_counter = 0
            continue

        # Clause heading: outlineLvl >= 2 OR 3-level numbering pattern ("%1.%2.%3" / "%4.%5.%6")
        # OR explicit X.Y.Z clause OR bold standalone heading inside an Appendix/Chapter
        is_clause_heading = (
            (outline_lvl is not None and outline_lvl >= 2)
            or (placeholder_count >= 3 and _is_heading_title(text))
            or bool(RE_STD_CLAUSE.match(text) and _is_heading_title(RE_STD_CLAUSE.match(text).group(2)))  # type: ignore[union-attr]
            or (
                chapter_prefix is not None
                and sec_counter > 0
                and num_id is None
                and _is_bold_heading_paragraph(p, text)
            )
        )
        if is_clause_heading:
            if RE_STD_CLAUSE.match(text):
                cl_id = RE_STD_CLAUSE.match(text).group(1)  # type: ignore[union-attr]
                parts = cl_id.split(".")
                if len(parts) >= 3 and parts[2].isdigit():
                    clause_counter = int(parts[2])
                lines.append((text, True))
            else:
                if sec_counter == 0:
                    sec_counter = 1
                clause_counter += 1
                prefix = chapter_prefix or "1"
                lines.append((f"{prefix}.{sec_counter}.{clause_counter} {text}", True))
            letter_counter = 0
            roman_counter = 0
            continue

        # Already explicitly labeled text (NOTE:, a), i., etc.)
        if RE_NOTE_LINE.match(text) or RE_LETTER_ITEM.match(text) or RE_ROMAN_ITEM.match(text):
            lines.append((text, True))
            continue

        # Check Word automatic list numbering (<w:numPr>)
        if num_id is not None:
            ilvl_int = int(ilvl) if (ilvl and ilvl.isdigit()) else 0

            if num_fmt == "lowerRoman" or (not num_fmt and ilvl_int >= 1):
                roman_counter += 1
                lines.append((f"{_int_to_roman(roman_counter)}. {text}", True))
            elif num_fmt == "lowerLetter" or (not num_fmt and ilvl_int == 0):
                letter_counter += 1
                roman_counter = 0
                lines.append((f"{_int_to_letter(letter_counter)}) {text}", True))
            elif num_fmt == "bullet":
                lines.append((f"• {text}", True))
            elif num_fmt == "decimal":
                if ilvl_int >= 1:
                    roman_counter += 1
                    lines.append((f"{_int_to_roman(roman_counter)}. {text}", True))
                else:
                    letter_counter += 1
                    roman_counter = 0
                    lines.append((f"{_int_to_letter(letter_counter)}) {text}", True))
            else:
                letter_counter += 1
                roman_counter = 0
                lines.append((f"{_int_to_letter(letter_counter)}) {text}", True))
            continue

        # Normal paragraph (stem or continuation)
        letter_counter = 0
        roman_counter = 0
        lines.append((text, True))

    return lines, max(1, len(lines) // 30), meta_hints


def _extract_lines_from_text(file_bytes: bytes) -> tuple[list[tuple[str, bool]], int, dict[str, str]]:
    text = file_bytes.decode("utf-8", errors="replace")
    raw_lines = text.splitlines()
    lines: list[tuple[str, bool]] = []
    prev_blank = False
    for ln in raw_lines:
        stripped = ln.strip()
        if not stripped:
            prev_blank = True
            continue
        lines.append((stripped, prev_blank))
        prev_blank = False
    return lines, max(1, len(lines) // 40), {}


def _parse_technical_standard(lines: list[tuple[str, bool]]) -> list[CheckoffChapter]:
    chapters: list[CheckoffChapter] = []
    current_chapter: Optional[CheckoffChapter] = None
    current_section: Optional[CheckoffSection] = None
    current_clause: Optional[CheckoffClause] = None
    in_glossary = False

    def ensure_chapter(ch_id: str, title: str, informational: bool = False) -> CheckoffChapter:
        ch = CheckoffChapter(
            chapter_id=ch_id,
            title=title,
            included=not informational,
            is_informational=informational,
        )
        chapters.append(ch)
        return ch

    for raw, is_para_gap in lines:
        line = raw.strip()
        if not line:
            continue

        # Skip stray TOC dot-leader lines if any survived
        if RE_TOC_DOTS.search(line):
            continue

        # Check Glossary boundary
        if RE_STD_GLOSSARY.match(line):
            in_glossary = True
            current_chapter = ensure_chapter("Glossary", "Glossary of Key Terms", informational=True)
            current_section = CheckoffSection(section_id="Glossary", title="Glossary of Key Terms", included=False)
            current_chapter.sections.append(current_section)
            current_clause = CheckoffClause(clause_id="Glossary", title="Definitions", included=False)
            current_section.clauses.append(current_clause)
            continue

        if in_glossary:
            continue

        # Chapter heading
        m_ch = RE_STD_CHAPTER.match(line)
        if m_ch and _is_heading_title(m_ch.group(2)):
            ch_id, ch_title = m_ch.group(1).strip(), m_ch.group(2).strip()
            is_intro = ch_id.lower().endswith(" 1") or "introduction" in ch_title.lower()
            current_chapter = ensure_chapter(ch_id, ch_title, informational=is_intro)
            current_section = None
            current_clause = None
            continue

        # Appendix heading
        m_app = RE_STD_APPENDIX.match(line)
        if m_app and _is_heading_title(m_app.group(2)):
            app_id, app_title = m_app.group(1).strip(), m_app.group(2).strip()
            current_chapter = ensure_chapter(app_id, app_title, informational=False)
            current_section = None
            current_clause = None
            continue

        # Clause heading (e.g., 2.2.1 System Clock, A.2.3 Risk Management)
        m_cl = RE_STD_CLAUSE.match(line)
        if m_cl and _is_heading_title(m_cl.group(2)):
            cl_id, cl_title = m_cl.group(1).strip(), m_cl.group(2).strip()
            if current_chapter is None:
                prefix = cl_id.split(".")[0]
                ch_label = f"Appendix {prefix}" if prefix.isalpha() else f"Chapter {prefix}"
                current_chapter = ensure_chapter(ch_label, "Technical Requirements", informational=False)
            if current_section is None:
                sec_id = ".".join(cl_id.split(".")[:2])
                current_section = CheckoffSection(
                    section_id=sec_id,
                    title=current_chapter.title,
                    included=current_chapter.included,
                )
                current_chapter.sections.append(current_section)
            current_clause = CheckoffClause(
                clause_id=cl_id,
                title=cl_title,
                included=current_chapter.included,
            )
            current_section.clauses.append(current_clause)
            continue

        # Section heading (e.g., 2.2 System Clock Requirements, A.2 Internal Control Procedures)
        m_sec = RE_STD_SECTION.match(line)
        if m_sec and _is_heading_title(m_sec.group(2)):
            sec_id, sec_title = m_sec.group(1).strip(), m_sec.group(2).strip()
            if current_chapter is None:
                prefix = sec_id.split(".")[0]
                ch_label = f"Appendix {prefix}" if prefix.isalpha() else f"Chapter {prefix}"
                current_chapter = ensure_chapter(ch_label, "Technical Requirements", informational=False)
            current_section = CheckoffSection(
                section_id=sec_id,
                title=sec_title,
                included=current_chapter.included,
            )
            current_chapter.sections.append(current_section)
            current_clause = None
            continue

        # Body content inside a clause (or directly inside a section if standard uses 2-level numbering)
        if current_clause is None:
            if current_section is not None:
                current_clause = CheckoffClause(
                    clause_id=current_section.section_id,
                    title=current_section.title,
                    included=current_section.included,
                )
                current_section.clauses.append(current_clause)
            else:
                continue

        # NOTE: callout
        m_note = RE_NOTE_LINE.match(line)
        if m_note:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="note",
                    label="NOTE:",
                    text=m_note.group(1).strip(),
                    testable=False,
                    included=True,
                )
            )
            continue

        # Roman numeral sub-item (i., ii., iii., iv., ... including viii.Deposit)
        m_rom = RE_ROMAN_ITEM.match(line)
        if m_rom and m_rom.group(1):
            label = f"{m_rom.group(1).lower()}."
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="roman",
                    label=label,
                    text=m_rom.group(2).strip(),
                    testable=True,
                    included=True,
                )
            )
            continue

        # Letter sub-item (a), b), c) ...)
        m_let = RE_LETTER_ITEM.match(line)
        if m_let:
            label = f"{m_let.group(1)})"
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="letter",
                    label=label,
                    text=m_let.group(2).strip(),
                    testable=True,
                    included=True,
                )
            )
            continue

        # Bullet sub-item
        m_bul = RE_BULLET_ITEM.match(line)
        if m_bul:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="letter",
                    label="•",
                    text=m_bul.group(1).strip(),
                    testable=True,
                    included=True,
                )
            )
            continue

        # Continuation line or new stem paragraph
        if current_clause.items:
            prev = current_clause.items[-1]
            # Start a new stem paragraph if there was a clear vertical paragraph gap after a NOTE, complete stem, or complete list item
            if is_para_gap and (
                prev.level == "note"
                or (prev.level in ("stem", "letter", "roman") and prev.text.endswith((".", ":")))
            ):
                current_clause.items.append(
                    CheckoffItem(
                        id=_new_id(),
                        level="stem",
                        label="",
                        text=line,
                        testable=True,
                        included=True,
                    )
                )
            else:
                prev.text = f"{prev.text} {line}"
        else:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="stem",
                    label="",
                    text=line,
                    testable=True,
                    included=True,
                )
            )

    # Deduplicate any accidental empty TOC chapters if a real chapter with the same ID follows
    non_empty_ids = {
        ch.chapter_id.lower()
        for ch in chapters
        if any(len(s.clauses) > 0 for s in ch.sections)
    }
    chapters = [
        ch
        for ch in chapters
        if any(len(s.clauses) > 0 for s in ch.sections)
        or ch.chapter_id.lower() not in non_empty_ids
    ]

    _classify_testability(chapters)
    return chapters


def _parse_law_ordinance(lines: list[tuple[str, bool]]) -> list[CheckoffChapter]:
    """Parse numbered laws, ordinances, and regulations (EN / PT / ES)."""
    chapters: list[CheckoffChapter] = []
    current_chapter: Optional[CheckoffChapter] = None
    current_section: Optional[CheckoffSection] = None
    current_clause: Optional[CheckoffClause] = None

    def ensure_chapter(ch_id: str, title: str) -> CheckoffChapter:
        ch = CheckoffChapter(chapter_id=ch_id, title=title or ch_id, included=True)
        chapters.append(ch)
        return ch

    def ensure_section(sec_id: str, title: str) -> CheckoffSection:
        nonlocal current_chapter
        if current_chapter is None:
            current_chapter = ensure_chapter("Regulatory Provisions", "General Provisions")
        sec = CheckoffSection(section_id=sec_id, title=title or sec_id, included=True)
        current_chapter.sections.append(sec)
        return sec

    for raw, _is_gap in lines:
        line = raw.strip()
        if not line:
            continue

        m_ch = RE_LAW_CHAPTER.match(line)
        if m_ch:
            ch_id = m_ch.group(1).strip()
            ch_title = m_ch.group(2).strip() or ch_id
            current_chapter = ensure_chapter(ch_id, ch_title)
            current_section = ensure_section(ch_id, ch_title)
            current_clause = None
            continue

        m_art = RE_LAW_ARTICLE.match(line)
        if m_art:
            art_id = m_art.group(1).strip()
            rest = m_art.group(2).strip()
            if current_section is None:
                current_section = ensure_section("Provisions", "Regulatory Requirements")
            current_clause = CheckoffClause(
                clause_id=art_id,
                title=f"Requirement ({art_id})",
                included=True,
            )
            if rest:
                current_clause.items.append(
                    CheckoffItem(
                        id=_new_id(),
                        level="stem",
                        label="",
                        text=rest,
                        testable=True,
                        included=True,
                    )
                )
            current_section.clauses.append(current_clause)
            continue

        if current_clause is None:
            continue

        m_par = RE_LAW_PARAGRAPH.match(line)
        if m_par:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="letter",
                    label=m_par.group(1).strip(),
                    text=m_par.group(2).strip(),
                    testable=True,
                    included=True,
                )
            )
            continue

        m_inc = RE_LAW_INCISO.match(line)
        if m_inc:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="roman",
                    label=f"{m_inc.group(1)}.",
                    text=m_inc.group(2).strip(),
                    testable=True,
                    included=True,
                )
            )
            continue

        m_let = RE_LETTER_ITEM.match(line)
        if m_let:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="letter",
                    label=f"{m_let.group(1)})",
                    text=m_let.group(2).strip(),
                    testable=True,
                    included=True,
                )
            )
            continue

        # Continuation line
        if current_clause.items:
            current_clause.items[-1].text = f"{current_clause.items[-1].text} {line}"
        else:
            current_clause.items.append(
                CheckoffItem(
                    id=_new_id(),
                    level="stem",
                    label="",
                    text=line,
                    testable=True,
                    included=True,
                )
            )

    # Deduplicate any accidental empty TOC chapters if a real chapter with the same ID follows
    non_empty_ids = {
        ch.chapter_id.lower()
        for ch in chapters
        if any(len(s.clauses) > 0 for s in ch.sections)
    }
    chapters = [
        ch
        for ch in chapters
        if any(len(s.clauses) > 0 for s in ch.sections)
        or ch.chapter_id.lower() not in non_empty_ids
    ]

    _classify_testability(chapters)
    return chapters


def _classify_testability(chapters: list[CheckoffChapter]) -> None:
    """Apply compliance checkoff testability conventions."""
    for ch in chapters:
        for sec in ch.sections:
            for cl in sec.clauses:
                is_general_stmt = cl.title.strip().lower() == "general statement"
                items = cl.items
                for idx, item in enumerate(items):
                    if item.level == "note":
                        item.testable = False
                        continue

                    if is_general_stmt and ch.is_informational:
                        item.level = "info"
                        item.testable = False
                        continue

                    next_item = items[idx + 1] if idx + 1 < len(items) else None
                    has_letter_children = (
                        item.level == "stem"
                        and next_item is not None
                        and next_item.level == "letter"
                    )
                    has_roman_children = (
                        item.level in ("stem", "letter")
                        and next_item is not None
                        and next_item.level == "roman"
                    )

                    if is_general_stmt and not has_letter_children and not has_roman_children:
                        if not NORMATIVE_KEYWORDS.search(item.text) or len(items) == 1:
                            item.level = "info"
                            item.testable = False
                            continue

                    if item.text.rstrip().endswith(":") and (has_letter_children or has_roman_children):
                        item.testable = False
                    elif item.level == "stem" and (has_letter_children or has_roman_children):
                        item.testable = bool(NORMATIVE_KEYWORDS.search(item.text))
                    else:
                        item.testable = True


def compute_stats(doc: CheckoffDocument, total_pages: int = 0, elapsed: float = 0.0, fmt: str = "technical_standard") -> ParseStats:
    total_sections = 0
    total_clauses = 0
    total_items = 0
    testable_items = 0
    for ch in doc.chapters:
        total_sections += len(ch.sections)
        for sec in ch.sections:
            total_clauses += len(sec.clauses)
            for cl in sec.clauses:
                total_items += len(cl.items)
                testable_items += sum(1 for it in cl.items if it.testable)
    return ParseStats(
        total_pages=total_pages,
        total_chapters=len(doc.chapters),
        total_sections=total_sections,
        total_clauses=total_clauses,
        total_items=total_items,
        testable_items=testable_items,
        parse_seconds=round(elapsed, 2),
        detected_format=fmt,
    )


def parse_document_bytes(
    file_bytes: bytes,
    filename: str,
    doc_type_hint: str = "auto",
) -> CheckoffDocument:
    """Parse an uploaded PDF, DOCX, or TXT standard/law into a structured CheckoffDocument."""
    t0 = time.perf_counter()
    lower = filename.lower()

    if lower.endswith(".pdf"):
        lines, total_pages, meta_hints = _extract_lines_from_pdf(file_bytes)
    elif lower.endswith(".docx"):
        lines, total_pages, meta_hints = _extract_lines_from_docx(file_bytes)
    else:
        lines, total_pages, meta_hints = _extract_lines_from_text(file_bytes)

    detected_format = "technical_standard"
    if doc_type_hint == "law":
        chapters = _parse_law_ordinance(lines)
        detected_format = "law_ordinance"
    elif doc_type_hint == "standard":
        chapters = _parse_technical_standard(lines)
        detected_format = "technical_standard"
    else:
        chapters = _parse_technical_standard(lines)
        clause_count = sum(len(s.clauses) for c in chapters for s in c.sections)
        if clause_count == 0:
            law_chapters = _parse_law_ordinance(lines)
            law_clauses = sum(len(s.clauses) for c in law_chapters for s in c.sections)
            if law_clauses > 0:
                chapters = law_chapters
                detected_format = "law_ordinance"
            else:
                detected_format = "unstructured_text"
                fallback_clauses = [
                    CheckoffClause(
                        clause_id=f"REQ-{i + 1}",
                        title=f"Extracted Provision {i + 1}",
                        items=[
                            CheckoffItem(
                                id=_new_id(),
                                level="stem",
                                label="",
                                text=ln,
                                testable=True,
                                included=True,
                            )
                        ],
                    )
                    for i, (ln, _) in enumerate(lines[:200])
                ]
                chapters = [
                    CheckoffChapter(
                        chapter_id="Section 1",
                        title="Extracted Requirements",
                        sections=[
                            CheckoffSection(
                                section_id="1.1",
                                title="General Provisions",
                                clauses=fallback_clauses,
                            )
                        ],
                    )
                ]

    base_name = re.sub(r"\.(pdf|docx|txt)$", "", filename, flags=re.IGNORECASE).strip()
    std_code = meta_hints.get("standard_code", base_name)
    subtitle = meta_hints.get("subtitle", "")
    version = meta_hints.get("version", "Version 1.0")
    std_full = f"{std_code}: {subtitle}" if subtitle else std_code

    metadata = CheckoffMetadata(
        title=f"{std_code} Checkoff",
        standard_name=std_full,
        standard_version=version,
        checkoff_id=f"{re.sub(r'[^A-Za-z0-9]+', '-', std_code).strip('-')}-CHK",
        source_filename=filename,
        version_history_note=f"Newly created checkoff for {std_full} ({version}).",
    )

    parser_mode = (
        f"offline_ocr ({meta_hints['ocr_pages']}p)"
        if meta_hints.get("ocr_pages")
        else "offline_deterministic"
    )
    doc = CheckoffDocument(
        metadata=metadata,
        chapters=chapters,
        parser_mode=parser_mode,
    )
    doc.stats = compute_stats(doc, total_pages=total_pages, elapsed=time.perf_counter() - t0, fmt=detected_format)
    return doc

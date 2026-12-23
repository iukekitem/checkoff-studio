from __future__ import annotations

import base64
import io
from typing import Optional

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

from app.models import CheckoffDocument


FONT_NAME = "Times New Roman"
COLOR_MAROON = RGBColor(0x8B, 0x1A, 0x1A)
COLOR_NAVY = RGBColor(0x1F, 0x4E, 0x79)
COLOR_DARK = RGBColor(0x1A, 0x1A, 0x1A)
COLOR_MUTED = RGBColor(0x44, 0x44, 0x44)


def _set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top: int = 55, bottom: int = 55, left: int = 95, right: int = 95) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color: str = "404040", sz: str = "4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_no_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="none"/>'
        '  <w:left w:val="none"/>'
        '  <w:bottom w:val="none"/>'
        '  <w:right w:val="none"/>'
        '  <w:insideH w:val="none"/>'
        '  <w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _set_paragraph_bottom_border(paragraph, color: str = "2B2B2B", sz: str = "18") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="2" w:color="{color}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def _set_paragraph_top_border(paragraph, color: str = "2B2B2B", sz: str = "18") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="3" w:color="{color}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def _add_field(paragraph, field_text: str, bold: bool = True, color: RGBColor = COLOR_NAVY, size_pt: float = 9.0) -> None:
    run = paragraph.add_run()
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = color
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_text} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def _add_dropdown_sdt(cell, sdt_id: int, options: Optional[list[str]] = None, placeholder: str = "Choose an item.") -> None:
    """Insert a genuine Microsoft Word Dropdown List Content Control (<w:sdt>) inside a table cell."""
    opts = options or ["Pass", "Fail", "N/A"]
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)

    list_items_xml = [
        f'<w:listItem w:displayText="{placeholder}" w:value="{placeholder}"/>'
    ]
    for opt in opts:
        list_items_xml.append(f'<w:listItem w:displayText="{opt}" w:value="{opt}"/>')

    sdt_xml = (
        f'<w:sdt {nsdecls("w")}>'
        f"  <w:sdtPr>"
        f'    <w:id w:val="{sdt_id}"/>'
        f"    <w:showingPlcHdr/>"
        f"    <w:dropDownList>"
        f'      {"".join(list_items_xml)}'
        f"    </w:dropDownList>"
        f"  </w:sdtPr>"
        f"  <w:sdtContent>"
        f"    <w:r>"
        f"      <w:rPr>"
        f'        <w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}"/>'
        f'        <w:color w:val="333333"/>'
        f'        <w:sz w:val="19"/>'
        f"      </w:rPr>"
        f"      <w:t>{placeholder}</w:t>"
        f"    </w:r>"
        f"  </w:sdtContent>"
        f"</w:sdt>"
    )
    p._p.append(parse_xml(sdt_xml))


def _style_run(run, size_pt: float = 9.5, bold: bool = False, italic: bool = False, color: RGBColor = COLOR_DARK) -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def _set_col_widths(row, widths_inches: list[float]) -> None:
    for cell, w in zip(row.cells, widths_inches):
        cell.width = Inches(w)


def _build_header(section, checkoff_doc: CheckoffDocument, logo_bytes: Optional[bytes]) -> None:
    meta = checkoff_doc.metadata
    header = section.header
    header.is_linked_to_previous = False

    # Clear default empty paragraph
    p0 = header.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(0)

    # Top metadata grid
    tbl = header.add_table(rows=1, cols=3, width=Inches(7.3))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_no_borders(tbl)
    _set_col_widths(tbl.rows[0], [1.25, 2.75, 3.30])

    # Col 0: Logo or default compliance badge
    c_logo = tbl.cell(0, 0)
    c_logo.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p_logo = c_logo.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(0)
    if logo_bytes:
        try:
            r_img = p_logo.add_run()
            r_img.add_picture(io.BytesIO(logo_bytes), height=Inches(0.75))
        except Exception:
            r_txt = p_logo.add_run("CS")
            _style_run(r_txt, size_pt=18, bold=True, color=COLOR_NAVY)
    else:
        r_txt = p_logo.add_run("CHECKOFF")
        _style_run(r_txt, size_pt=11, bold=True, color=COLOR_NAVY)
        p_sub = c_logo.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(0)
        _style_run(p_sub.add_run("COMPLIANCE"), size_pt=7.0, bold=True, color=COLOR_MAROON)

    # Col 1: ID & Approved By
    c_mid = tbl.cell(0, 1)
    c_mid.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    p_id = c_mid.paragraphs[0]
    p_id.paragraph_format.space_before = Pt(0)
    p_id.paragraph_format.space_after = Pt(1)
    _style_run(p_id.add_run(f"ID:  {meta.checkoff_id}"), size_pt=9.0)
    p_app = c_mid.add_paragraph()
    p_app.paragraph_format.space_before = Pt(0)
    p_app.paragraph_format.space_after = Pt(1)
    _style_run(p_app.add_run(f"Approved By:  {meta.approved_by}"), size_pt=9.0)

    # Col 2: Revision Date, Last Date Verified, Page X of Y
    c_right = tbl.cell(0, 2)
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    p_rev = c_right.paragraphs[0]
    p_rev.paragraph_format.space_before = Pt(0)
    p_rev.paragraph_format.space_after = Pt(1)
    _style_run(p_rev.add_run(f"Revision Date:  {meta.revision_date}"), size_pt=9.0)

    p_ver = c_right.add_paragraph()
    p_ver.paragraph_format.space_before = Pt(0)
    p_ver.paragraph_format.space_after = Pt(1)
    _style_run(p_ver.add_run(f"Last Date Verified:  {meta.last_verified}"), size_pt=9.0)

    p_pg = c_right.add_paragraph()
    p_pg.paragraph_format.space_before = Pt(0)
    p_pg.paragraph_format.space_after = Pt(1)
    _style_run(p_pg.add_run("Page:   "), size_pt=9.0)
    _add_field(p_pg, "PAGE", bold=True, color=COLOR_NAVY, size_pt=9.0)
    _style_run(p_pg.add_run(" of "), size_pt=9.0, bold=True, color=COLOR_NAVY)
    _add_field(p_pg, "NUMPAGES", bold=True, color=COLOR_NAVY, size_pt=9.0)

    # Maroon Title Banner
    p_title = header.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(4)
    p_title.paragraph_format.space_after = Pt(2)
    _style_run(p_title.add_run(meta.title), size_pt=13.0, bold=True, color=COLOR_MAROON)
    _set_paragraph_bottom_border(p_title, color="2B2B2B", sz="18")


def _build_footer(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    _set_paragraph_top_border(p, color="2B2B2B", sz="18")
    _style_run(
        p.add_run(
            "NOTE: Controlled compliance checkoff template. Prior to using this document, "
            "reviewers are responsible for verifying that this is the most current approved revision."
        ),
        size_pt=8.5,
        color=COLOR_DARK,
    )


def _build_cover_page(doc: Document, checkoff_doc: CheckoffDocument) -> None:
    meta = checkoff_doc.metadata

    # 1. File Number / Completed By metadata table
    meta_tbl = doc.add_table(rows=5, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(meta_tbl, color="404040", sz="6")
    labels = [
        "File Number:",
        "Item(s) Tested (ID & Version #'s):",
        "",
        "Completed By:",
        "Reviewed By:",
    ]
    for idx, label in enumerate(labels):
        row = meta_tbl.rows[idx]
        _set_col_widths(row, [2.75, 4.55])
        _set_row_cant_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        _set_cell_margins(c0, top=45, bottom=45, left=80, right=80)
        _set_cell_margins(c1, top=45, bottom=45, left=80, right=80)
        if label:
            _set_cell_shading(c0, "D9D9D9")
            p = c0.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            _style_run(p.add_run(label), size_pt=10.0, bold=True)
        else:
            c0.merge(c1)

    # 2. PLEASE NOTE block
    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(10)
    p_note.paragraph_format.space_after = Pt(10)
    r_prefix = p_note.add_run("PLEASE NOTE: ")
    _style_run(r_prefix, size_pt=9.5, bold=True)
    r_prefix.underline = True
    body_note = meta.jurisdiction_note
    if body_note.upper().startswith("PLEASE NOTE:"):
        body_note = body_note[len("PLEASE NOTE:"):].strip()
    _style_run(p_note.add_run(body_note), size_pt=9.5, bold=True)

    # 3. Conformance Criteria Table
    conf_tbl = doc.add_table(rows=8, cols=2)
    conf_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(conf_tbl, color="404040", sz="4")

    # Row 0: Blue header
    r0 = conf_tbl.rows[0]
    r0.cells[0].merge(r0.cells[1])
    _set_cell_shading(r0.cells[0], "8EAADB")
    _set_cell_margins(r0.cells[0], top=45, bottom=45, left=80, right=80)
    p = r0.cells[0].paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    _style_run(p.add_run("The format of this Conformance Criteria is as follows:"), size_pt=9.5, bold=True)

    # Row 1: Determination subheader
    r1 = conf_tbl.rows[1]
    r1.cells[0].merge(r1.cells[1])
    _set_cell_shading(r1.cells[0], "D9D9D9")
    _set_cell_margins(r1.cells[0], top=40, bottom=40, left=80, right=80)
    p = r1.cells[0].paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    _style_run(p.add_run("In the Determination column indicate one of the following:"), size_pt=9.5, bold=True)

    # Rows 2-4: Pass / Fail / N/A
    criteria = [
        ("Pass", "The element tested conforms to the requirements of the section;"),
        ("Fail", "The element tested does not conform to the requirements of the section;"),
        ("N/A", "This section is not applicable to the element being tested"),
    ]
    for offset, (code, desc) in enumerate(criteria, start=2):
        row = conf_tbl.rows[offset]
        _set_col_widths(row, [1.55, 5.75])
        _set_cell_margins(row.cells[0], top=35, bottom=35, left=80, right=80)
        _set_cell_margins(row.cells[1], top=35, bottom=35, left=80, right=80)
        p0 = row.cells[0].paragraphs[0]
        p0.paragraph_format.space_before = Pt(1)
        p0.paragraph_format.space_after = Pt(1)
        _style_run(p0.add_run(code), size_pt=9.5)
        p1 = row.cells[1].paragraphs[0]
        p1.paragraph_format.space_before = Pt(1)
        p1.paragraph_format.space_after = Pt(1)
        _style_run(p1.add_run(desc), size_pt=9.5)

    # Row 5: Internal Notes subheader
    r5 = conf_tbl.rows[5]
    r5.cells[0].merge(r5.cells[1])
    _set_cell_shading(r5.cells[0], "D9D9D9")
    _set_cell_margins(r5.cells[0], top=40, bottom=40, left=80, right=80)
    p = r5.cells[0].paragraphs[0]
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    _style_run(p.add_run("In the Internal Notes column indicate the following:"), size_pt=9.5, bold=True)

    # Rows 6-7: Internal Notes rules
    note_rules = [
        "Any condition or comment that may need to be included in the final compliance report.",
        "If N/A is listed in the Determination column, an explanation of why it is not applicable must be provided in accordance with internal checkoff and review policies.",
    ]
    for offset, rule in enumerate(note_rules, start=6):
        row = conf_tbl.rows[offset]
        row.cells[0].merge(row.cells[1])
        _set_cell_margins(row.cells[0], top=35, bottom=35, left=80, right=80)
        p = row.cells[0].paragraphs[0]
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        _style_run(p.add_run(rule), size_pt=9.5)

    # Spacer
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(6)
    p_sp.paragraph_format.space_after = Pt(6)

    # 4. Tested against Requirements Table
    req_tbl = doc.add_table(rows=1, cols=2)
    req_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(req_tbl, color="404040", sz="4")
    row = req_tbl.rows[0]
    _set_col_widths(row, [1.55, 5.75])
    c_left, c_right = row.cells[0], row.cells[1]
    _set_cell_shading(c_left, "D9D9D9")
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(c_left, top=80, bottom=80, left=80, right=80)
    _set_cell_margins(c_right, top=80, bottom=80, left=100, right=80)

    p_l = c_left.paragraphs[0]
    p_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _style_run(p_l.add_run("Tested against\nRequirements"), size_pt=10.0, bold=True)

    p_r0 = c_right.paragraphs[0]
    p_r0.paragraph_format.space_before = Pt(1)
    p_r0.paragraph_format.space_after = Pt(3)
    _style_run(p_r0.add_run(f"{meta.standard_name} ({meta.standard_version})"), size_pt=9.5, bold=True)

    included_chapters = [ch for ch in checkoff_doc.chapters if ch.included]
    for ch in included_chapters:
        p_ch = c_right.add_paragraph()
        p_ch.paragraph_format.left_indent = Inches(0.25)
        p_ch.paragraph_format.space_before = Pt(1)
        p_ch.paragraph_format.space_after = Pt(1)
        _style_run(p_ch.add_run(f"•  {ch.chapter_id}: {ch.title}"), size_pt=9.5)

    # 5. NOTE TO ENGINEER
    p_eng = doc.add_paragraph()
    p_eng.paragraph_format.space_before = Pt(14)
    p_eng.paragraph_format.space_after = Pt(6)
    _style_run(p_eng.add_run("NOTE TO ENGINEER: "), size_pt=9.5, bold=True)
    _style_run(
        p_eng.add_run(f"Definitions of terms used within this standard can be found in the Glossary of {meta.standard_name}."),
        size_pt=9.5,
        bold=True,
    )

    doc.add_page_break()


def _build_contents_page(doc: Document, checkoff_doc: CheckoffDocument) -> None:
    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr.paragraph_format.space_before = Pt(2)
    p_hdr.paragraph_format.space_after = Pt(10)
    r = p_hdr.add_run("Contents")
    _style_run(r, size_pt=12.0, bold=True)
    r.underline = True

    included_chapters = [ch for ch in checkoff_doc.chapters if ch.included]
    for ch in included_chapters:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        _style_run(p.add_run(f"{ch.chapter_id}: {ch.title}"), size_pt=10.5)

    p_vh = doc.add_paragraph()
    p_vh.paragraph_format.space_before = Pt(2)
    p_vh.paragraph_format.space_after = Pt(14)
    _style_run(p_vh.add_run("Version History"), size_pt=10.5)


def _build_requirement_tables(doc: Document, checkoff_doc: CheckoffDocument) -> None:
    col_widths = [0.65, 3.85, 1.25, 1.55]  # Total = 7.30 in
    sdt_counter = 100001

    included_chapters = [ch for ch in checkoff_doc.chapters if ch.included]
    for ch_idx, ch in enumerate(included_chapters):
        active_sections = [s for s in ch.sections if s.included and any(c.included for c in s.clauses)]
        if not active_sections:
            continue

        if ch_idx > 0:
            p_spacer = doc.add_paragraph()
            p_spacer.paragraph_format.space_before = Pt(8)
            p_spacer.paragraph_format.space_after = Pt(2)

        # Chapter Heading (Heading 1 centered)
        p_ch = doc.add_paragraph()
        p_ch.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ch.paragraph_format.space_before = Pt(6)
        p_ch.paragraph_format.space_after = Pt(6)
        p_ch.paragraph_format.keep_with_next = True
        _style_run(p_ch.add_run(f"{ch.chapter_id}: {ch.title}"), size_pt=16.0, bold=True)

        # Single cohesive table per Chapter
        tbl = doc.add_table(rows=0, cols=4)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borders(tbl, color="404040", sz="4")

        for sec in active_sections:
            active_clauses = [c for c in sec.clauses if c.included and any(it.included for it in c.items)]
            if not active_clauses:
                continue

            # Dark-gray Section Banner Row (spanning all 4 cols)
            sec_row = tbl.add_row()
            _set_col_widths(sec_row, col_widths)
            _set_row_cant_split(sec_row)
            merged_sec = sec_row.cells[0].merge(sec_row.cells[3])
            _set_cell_shading(merged_sec, "BFBFBF")
            _set_cell_margins(merged_sec, top=40, bottom=40, left=80, right=80)
            p_sec = merged_sec.paragraphs[0]
            p_sec.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_sec.paragraph_format.space_before = Pt(1)
            p_sec.paragraph_format.space_after = Pt(1)
            p_sec.paragraph_format.keep_with_next = True
            _style_run(p_sec.add_run(sec.title), size_pt=9.5, bold=True)

            for cl in active_clauses:
                active_items = [it for it in cl.items if it.included]
                if not active_items:
                    continue

                # Light-gray Clause Subheader Row: [blank] | Clause Title | Determination | Internal Notes
                hdr_row = tbl.add_row()
                _set_col_widths(hdr_row, col_widths)
                _set_row_cant_split(hdr_row)
                if len(tbl.rows) <= 2:
                    _set_row_header(hdr_row)
                headers = ["", cl.title, "Determination", "Internal Notes"]
                for col_i, h_text in enumerate(headers):
                    cell = hdr_row.cells[col_i]
                    _set_cell_shading(cell, "D9D9D9")
                    _set_cell_margins(cell, top=35, bottom=35, left=80, right=80)
                    p_h = cell.paragraphs[0]
                    p_h.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_i >= 2 else WD_ALIGN_PARAGRAPH.LEFT
                    p_h.paragraph_format.space_before = Pt(1)
                    p_h.paragraph_format.space_after = Pt(1)
                    p_h.paragraph_format.keep_with_next = True
                    _style_run(p_h.add_run(h_text), size_pt=9.5, bold=True)

                # Item rows for this clause
                clause_item_rows = []
                for item in active_items:
                    row = tbl.add_row()
                    _set_col_widths(row, col_widths)
                    _set_row_cant_split(row)
                    clause_item_rows.append(row)

                    for c in row.cells:
                        _set_cell_margins(c, top=40, bottom=40, left=80, right=80)

                    # Full-width merged row for NOTE / info / non-testable stems
                    if item.level in ("note", "info") or not item.testable:
                        merged_body = row.cells[1].merge(row.cells[3])
                        p_b = merged_body.paragraphs[0]
                        p_b.paragraph_format.space_before = Pt(1)
                        p_b.paragraph_format.space_after = Pt(1)
                        if item.level == "note":
                            _style_run(p_b.add_run("NOTE: "), size_pt=9.0, bold=True, italic=True)
                            _style_run(p_b.add_run(item.text), size_pt=9.0, italic=True)
                        else:
                            if item.level == "letter":
                                p_b.paragraph_format.left_indent = Inches(0.18)
                            elif item.level == "roman":
                                p_b.paragraph_format.left_indent = Inches(0.36)
                            prefix = f"{item.label}  " if item.label else ""
                            _style_run(p_b.add_run(f"{prefix}{item.text}"), size_pt=9.5)
                    else:
                        # Testable row: Col 1 text + Col 2 Word Dropdown + Col 3 Internal Notes
                        p_b = row.cells[1].paragraphs[0]
                        p_b.paragraph_format.space_before = Pt(1)
                        p_b.paragraph_format.space_after = Pt(1)
                        if item.level == "letter":
                            p_b.paragraph_format.left_indent = Inches(0.18)
                        elif item.level == "roman":
                            p_b.paragraph_format.left_indent = Inches(0.36)
                        prefix = f"{item.label}  " if item.label else ""
                        _style_run(p_b.add_run(f"{prefix}{item.text}"), size_pt=9.5)

                        row.cells[2].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                        _add_dropdown_sdt(row.cells[2], sdt_id=sdt_counter)
                        sdt_counter += 1

                # Vertically merge Column 0 across all rows of this clause & set Clause ID
                if clause_item_rows:
                    top_cell = clause_item_rows[0].cells[0]
                    if len(clause_item_rows) > 1:
                        top_cell.merge(clause_item_rows[-1].cells[0])
                    top_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    p_cid = top_cell.paragraphs[0]
                    p_cid.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cid.paragraph_format.space_before = Pt(1)
                    p_cid.paragraph_format.space_after = Pt(1)
                    _style_run(p_cid.add_run(cl.clause_id), size_pt=9.5, bold=True)


def _build_version_history(doc: Document, checkoff_doc: CheckoffDocument) -> None:
    meta = checkoff_doc.metadata

    p_vh = doc.add_paragraph()
    p_vh.paragraph_format.space_before = Pt(16)
    p_vh.paragraph_format.space_after = Pt(2)
    _style_run(p_vh.add_run("Version History"), size_pt=13.0, bold=False)

    p_hint = doc.add_paragraph()
    p_hint.paragraph_format.space_before = Pt(0)
    p_hint.paragraph_format.space_after = Pt(4)
    _style_run(
        p_hint.add_run(
            "All version history, to date, is in hidden text. "
            "To view the version history in its entirety, please select Ctrl + Shift + *"
        ),
        size_pt=9.5,
        bold=True,
    )

    vh_tbl = doc.add_table(rows=1, cols=3)
    vh_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(vh_tbl, color="404040", sz="4")
    row = vh_tbl.rows[0]
    _set_col_widths(row, [1.10, 0.75, 5.45])
    values = [meta.revision_date, meta.author_initials or "QA", meta.version_history_note]
    for idx, val in enumerate(values):
        cell = row.cells[idx]
        _set_cell_margins(cell, top=35, bottom=35, left=75, right=75)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx < 2 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        _style_run(p.add_run(val), size_pt=9.0)


def generate_docx_bytes(checkoff_doc: CheckoffDocument, logo_base64: Optional[str] = None) -> bytes:
    """Generate a native Microsoft Word (.docx) compliance checkoff with Pass/Fail/N/A dropdowns."""
    doc = Document()

    # Configure US Letter & standard margins
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.left_margin = Inches(0.60)
    section.right_margin = Inches(0.60)
    section.top_margin = Inches(1.45)
    section.bottom_margin = Inches(0.85)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(9.5)

    logo_bytes: Optional[bytes] = None
    if logo_base64:
        try:
            raw_b64 = logo_base64.split(",", 1)[1] if "," in logo_base64 else logo_base64
            logo_bytes = base64.b64decode(raw_b64)
        except Exception:
            logo_bytes = None

    _build_header(section, checkoff_doc, logo_bytes)
    _build_footer(section)
    _build_cover_page(doc, checkoff_doc)
    _build_contents_page(doc, checkoff_doc)
    _build_requirement_tables(doc, checkoff_doc)
    _build_version_history(doc, checkoff_doc)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

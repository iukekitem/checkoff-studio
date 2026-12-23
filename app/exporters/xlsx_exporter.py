from __future__ import annotations

import io
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from app.models import CheckoffDocument


def generate_xlsx_bytes(checkoff_doc: CheckoffDocument) -> bytes:
    """Generate a SharePoint-ready Excel (.xlsx) workbook with Pass/Fail/N/A dropdowns."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Checkoff_Items"

    headers = [
        "Chapter",
        "Section",
        "Clause_ID",
        "Clause_Title",
        "Item_Label",
        "Requirement_Text",
        "Row_Type",
        "Determination",
        "Internal_Notes",
        "Status",
    ]

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1A1A1A")
    note_font = Font(name="Calibri", size=10, italic=True, color="555555")
    note_fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
    thin_side = Side(style="thin", color="CCCCCC")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
    ws.row_dimensions[1].height = 26

    # Data Validation for Determination column (Column H)
    dv = DataValidation(type="list", formula1='"Pass,Fail,N/A"', allow_blank=True)
    dv.prompt = "Select Pass, Fail, or N/A"
    dv.promptTitle = "Determination"
    ws.add_data_validation(dv)

    row_num = 2
    testable_count = 0
    for ch in checkoff_doc.chapters:
        if not ch.included:
            continue
        for sec in ch.sections:
            if not sec.included:
                continue
            for cl in sec.clauses:
                if not cl.included:
                    continue
                for item in cl.items:
                    if not item.included:
                        continue
                    row_type = "Testable" if item.testable else item.level.upper()
                    ws.append(
                        [
                            f"{ch.chapter_id}: {ch.title}",
                            f"{sec.section_id} {sec.title}".strip(),
                            cl.clause_id,
                            cl.title,
                            item.label,
                            item.text,
                            row_type,
                            "" if item.testable else "—",
                            "",
                            "Draft",
                        ]
                    )
                    is_note = item.level in ("note", "info") or not item.testable
                    for col_idx in range(1, len(headers) + 1):
                        c = ws.cell(row=row_num, column=col_idx)
                        c.font = note_font if is_note else body_font
                        if is_note:
                            c.fill = note_fill
                        c.border = cell_border
                        c.alignment = Alignment(
                            horizontal="center" if col_idx in (3, 5, 7, 8, 10) else "left",
                            vertical="top",
                            wrap_text=True,
                        )
                    if item.testable:
                        dv.add(ws.cell(row=row_num, column=8))
                        testable_count += 1
                    row_num += 1

    # Column widths
    widths = [26, 26, 12, 26, 10, 68, 12, 16, 30, 12]
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{max(1, row_num - 1)}"

    # Sheet 2: Metadata Summary
    ws_meta = wb.create_sheet(title="Summary_Metadata")
    meta = checkoff_doc.metadata
    meta_rows = [
        ("Checkoff Title", meta.title),
        ("Checkoff ID", meta.checkoff_id),
        ("Source Standard / Regulation", meta.standard_name),
        ("Version", meta.standard_version),
        ("Revision Date", meta.revision_date),
        ("Last Date Verified", meta.last_verified),
        ("Approved By", meta.approved_by),
        ("Author Initials", meta.author_initials),
        ("Source Filename", meta.source_filename),
        ("Parser Mode", checkoff_doc.parser_mode),
        ("Total Exported Rows", row_num - 2),
        ("Total Testable Dropdown Items", testable_count),
    ]
    for idx, (k, v) in enumerate(meta_rows, start=1):
        c1 = ws_meta.cell(row=idx, column=1, value=k)
        c2 = ws_meta.cell(row=idx, column=2, value=v)
        c1.font = Font(name="Calibri", size=10, bold=True)
        c2.font = Font(name="Calibri", size=10)
        c1.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        c1.border = cell_border
        c2.border = cell_border
    ws_meta.column_dimensions["A"].width = 30
    ws_meta.column_dimensions["B"].width = 55

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

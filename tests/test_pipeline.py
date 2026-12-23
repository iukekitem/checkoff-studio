from __future__ import annotations

import io
import zipfile
import pymupdf
from lxml import etree
from openpyxl import load_workbook
from fastapi.testclient import TestClient

from app.main import app
from app.parsers.pdf_parser import parse_document_bytes
from app.parsers.sample_data import load_sample_standard
from app.exporters.docx_exporter import generate_docx_bytes
from app.exporters.xlsx_exporter import generate_xlsx_bytes

client = TestClient(app)


def test_technical_standard_sample_parser():
    doc = load_sample_standard()
    assert doc.stats.detected_format == "technical_standard"
    assert len(doc.chapters) == 4  # Chapter 1, 2, 3, 4

    # Chapter 1 (Introduction) should be marked informational & excluded by default
    ch1 = doc.chapters[0]
    assert ch1.chapter_id == "Chapter 1"
    assert ch1.is_informational is True
    assert ch1.included is False

    # Chapter 2 should be included and contain 2.2.1 with letter sub-items & 2.3.1 with roman + NOTE
    ch2 = doc.chapters[1]
    assert ch2.included is True
    clauses = [c for s in ch2.sections for c in s.clauses]
    clause_ids = [c.clause_id for c in clauses]
    assert "2.2.1" in clause_ids
    assert "2.3.1" in clause_ids

    c231 = next(c for c in clauses if c.clause_id == "2.3.1")
    levels = [it.level for it in c231.items]
    assert "letter" in levels
    assert "roman" in levels
    assert "note" in levels

    # NOTE items must never get a Pass/Fail/N/A dropdown
    note_items = [it for it in c231.items if it.level == "note"]
    assert all(not it.testable for it in note_items)
    assert doc.stats.testable_items > 10


def test_law_ordinance_portuguese_parser():
    law_text = """CAPÍTULO I - DISPOSIÇÕES GERAIS
Art. 1º Os operadores de apostas de quota fixa deverão manter registros auditáveis de todas as transações financeiras.
§ 1º Os registros deverão ser armazenados por no mínimo 5 (cinco) anos.
I - Identificação única da aposta;
II - Data e hora da realização da aposta;
Art. 2º É proibida a participação de menores de dezoito anos.
"""
    doc = parse_document_bytes(law_text.encode("utf-8"), filename="Portaria_Regulatoria_2026.txt", doc_type_hint="auto")
    assert doc.stats.detected_format == "law_ordinance"
    assert doc.stats.total_clauses == 2
    clauses = [c for ch in doc.chapters for s in ch.sections for c in s.clauses]
    assert clauses[0].clause_id == "Art. 1º"
    assert clauses[1].clause_id == "Art. 2º"
    assert any(it.label == "§ 1º" for it in clauses[0].items)
    assert any(it.label == "I." for it in clauses[0].items)


def test_docx_export_has_native_word_dropdowns_and_fields():
    doc = load_sample_standard()
    docx_bytes = generate_docx_bytes(doc)
    assert len(docx_bytes) > 10_000

    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

        # Verify native Word Dropdown Content Controls (<w:sdt><w:sdtPr><w:dropDownList>)
        dropdowns = doc_xml.xpath("//w:sdt/w:sdtPr/w:dropDownList", namespaces=ns)
        assert len(dropdowns) >= 15

        first_items = dropdowns[0].xpath("./w:listItem/@w:value", namespaces=ns)
        assert first_items == ["Choose an item.", "Pass", "Fail", "N/A"]

        # Verify Cover Page & Version History text exist
        all_text = " ".join(doc_xml.xpath("//w:t/text()", namespaces=ns))
        assert "Conformance Criteria" in all_text
        assert "Tested against" in all_text
        assert "Version History" in all_text

        # Verify Header has PAGE and NUMPAGES fields
        header_files = [n for n in zf.namelist() if n.startswith("word/header") and n.endswith(".xml")]
        assert header_files
        hdr_instr = []
        for hf in header_files:
            hx = etree.fromstring(zf.read(hf))
            hdr_instr.extend(hx.xpath("//w:instrText/text()", namespaces=ns))
        joined_instr = " ".join(hdr_instr)
        assert "PAGE" in joined_instr
        assert "NUMPAGES" in joined_instr


def test_xlsx_export_has_sharepoint_columns_and_validation():
    doc = load_sample_standard()
    xlsx_bytes = generate_xlsx_bytes(doc)
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    assert "Checkoff_Items" in wb.sheetnames
    assert "Summary_Metadata" in wb.sheetnames

    ws = wb["Checkoff_Items"]
    headers = [cell.value for cell in ws[1]]
    assert headers == [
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
    assert ws.max_row > 15
    assert len(ws.data_validations.dataValidation) == 1
    assert ws.data_validations.dataValidation[0].formula1 == '"Pass,Fail,N/A"'


def test_fastapi_endpoints():
    r_index = client.get("/")
    assert r_index.status_code == 200
    assert "Checkoff Studio" in r_index.text

    r_sample = client.post("/api/sample")
    assert r_sample.status_code == 200
    sample_doc = r_sample.json()

    r_docx = client.post("/api/export/docx", json={"document": sample_doc})
    assert r_docx.status_code == 200
    assert "wordprocessingml" in r_docx.headers["content-type"]

    r_xlsx = client.post("/api/export/xlsx", json={"document": sample_doc})
    assert r_xlsx.status_code == 200
    assert "spreadsheetml" in r_xlsx.headers["content-type"]

    r_json = client.post("/api/export/json", json={"document": sample_doc})
    assert r_json.status_code == 200
    payload = r_json.json()
    assert payload["target"] == "Microsoft_Power_Automate_SharePoint_List"
    assert payload["item_count"] > 10


def test_pdf_visual_line_reconstruction_for_tabbed_pdf():
    """Simulate a Word-exported PDF where section/clause numbers and bullets are in separate X-columns."""
    pdf = pymupdf.open()

    p1 = pdf.new_page()
    p1.insert_text((72, 90), "Table of Contents")
    p1.insert_text((72, 120), "Chapter 2: Platform/System Requirements............................................ 10")
    p1.insert_text((72, 140), "2.2 System Clock Requirements...................................................... 10")
    p1.insert_text((72, 160), "2.3 Control Program Requirements................................................... 11")

    p2 = pdf.new_page()
    p2.insert_text((72, 30), "STD-01 – Technical Standard for Regulated Systems")
    p2.insert_text((450, 30), "Version 2.0")
    p2.insert_text((72, 100), "Chapter 2:")
    p2.insert_text((145, 100), "Platform/System Requirements")
    p2.insert_text((72, 130), "2.2")
    p2.insert_text((110, 130), "System Clock Requirements")
    p2.insert_text((72, 160), "2.2.1")
    p2.insert_text((115, 160), "System Clock")
    p2.insert_text((72, 185), "The system shall maintain an internal clock for:")
    p2.insert_text((85, 205), "a)")
    p2.insert_text((105, 205), "Time stamping of all transactions;")
    p2.insert_text((105, 225), "viii.Deposit authorization number or equivalent;")
    p2.insert_text((72, 760), "Copyright © 2026 All Rights Reserved")

    pdf_bytes = pdf.tobytes()
    pdf.close()

    doc = parse_document_bytes(pdf_bytes, filename="STD-01_v2.0.pdf", doc_type_hint="auto")
    assert doc.stats.detected_format == "technical_standard"
    assert len(doc.chapters) == 1
    assert doc.chapters[0].chapter_id == "Chapter 2"
    clauses = [c for s in doc.chapters[0].sections for c in s.clauses]
    assert len(clauses) == 1
    assert clauses[0].clause_id == "2.2.1"
    assert clauses[0].title == "System Clock"
    labels = [it.label for it in clauses[0].items]
    assert "a)" in labels
    assert "viii." in labels


def test_docx_standard_auto_numbered_headings_and_lists():
    """Verify .docx standards with Word Heading 2/3 auto-numbering & list numPr parse all chapters/clauses."""
    from docx import Document as DocxDocument
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    d = DocxDocument()
    d.add_paragraph("Chapter 2: Platform/System Requirements", style="Heading 1")
    d.add_paragraph("Introduction", style="Heading 2")
    d.add_paragraph("General Statement", style="Heading 3")
    d.add_paragraph("The system shall conform to applicable requirements.")
    d.add_paragraph("System Clock Requirements", style="Heading 2")
    d.add_paragraph("System Clock", style="Heading 3")
    d.add_paragraph("The system shall maintain an internal clock for:")

    p_a = d.add_paragraph("Time stamping of all transactions;")
    p_a._p.get_or_add_pPr().append(
        parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="99"/></w:numPr>')
    )
    p_i = d.add_paragraph("The date and time of the verification;")
    p_i._p.get_or_add_pPr().append(
        parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="1"/><w:numId w:val="99"/></w:numPr>')
    )

    d.add_paragraph("Appendix\xa0A: Internal Control Procedures", style="Heading 1")
    d.add_paragraph("Internal Control Procedures", style="Heading 2")
    d.add_paragraph("Risk Management", style="Heading 3")
    d.add_paragraph("The operation shall maintain documented risk procedures.")

    buf = io.BytesIO()
    d.save(buf)

    parsed = parse_document_bytes(buf.getvalue(), filename="STD-01_v2.0.docx", doc_type_hint="auto")
    assert parsed.stats.detected_format == "technical_standard"
    assert len(parsed.chapters) == 2
    ch2_clauses = [c.clause_id for s in parsed.chapters[0].sections for c in s.clauses]
    assert ch2_clauses == ["2.1.1", "2.2.1"]
    c221 = parsed.chapters[0].sections[1].clauses[0]
    assert any(it.label == "a)" for it in c221.items)
    assert any(it.label == "i." for it in c221.items)
    appa_clauses = [c.clause_id for s in parsed.chapters[1].sections for c in s.clauses]
    assert appa_clauses == ["A.1.1"]


def test_docx_auto_numbered_heading1_chapters():
    """Verify .docx where even Heading 1 ('Chapter 1:', 'Chapter 2:') is Word auto-numbered."""
    from docx import Document as DocxDocument

    d = DocxDocument()
    d.add_paragraph("Introduction to Regulated Systems", style="Heading 1")
    d.add_paragraph("Introduction", style="Heading 2")
    d.add_paragraph("General Statement", style="Heading 3")
    d.add_paragraph("Intro text.")
    d.add_paragraph("Platform/System Requirements", style="Heading 1")
    d.add_paragraph("System Clock Requirements", style="Heading 2")
    d.add_paragraph("System Clock", style="Heading 3")
    d.add_paragraph("The system shall maintain an internal clock.")

    buf = io.BytesIO()
    d.save(buf)

    parsed = parse_document_bytes(buf.getvalue(), filename="STD-01.docx", doc_type_hint="auto")
    assert [ch.chapter_id for ch in parsed.chapters] == ["Chapter 1", "Chapter 2"]
    assert parsed.chapters[0].included is False
    assert parsed.chapters[1].included is True
    assert [c.clause_id for s in parsed.chapters[1].sections for c in s.clauses] == ["2.1.1"]


def test_docx_appendix_custom_bold_and_heading6_clauses():
    """Verify Appendix clauses like C.1.2 using bold headings or Heading 6+ are split cleanly."""
    from docx import Document as DocxDocument

    d = DocxDocument()
    d.add_paragraph("Appendix C: Third-Party Service Providers and Solutions", style="Heading 1")
    d.add_paragraph("Geolocation Service Providers and Solutions", style="Heading 2")
    p_c1 = d.add_paragraph()
    r1 = p_c1.add_run("Geolocation Verification Capabilities")
    r1.bold = True
    d.add_paragraph("The geolocation solution shall support location checks:")
    d.add_paragraph("f) Support enforcement of geolocation requirements.")

    p_c2 = d.add_paragraph()
    r2 = p_c2.add_run("Device and Application Integrity")
    r2.bold = True
    d.add_paragraph("The geolocation solution shall employ multiple detection mechanisms:")
    d.add_paragraph("a) Monitor the application for unauthorized runtime interference;")

    buf = io.BytesIO()
    d.save(buf)

    parsed = parse_document_bytes(buf.getvalue(), filename="STD-01.docx", doc_type_hint="auto")
    assert len(parsed.chapters) == 1
    assert parsed.chapters[0].chapter_id == "Appendix C"
    clauses = [c for s in parsed.chapters[0].sections for c in s.clauses]
    assert [c.clause_id for c in clauses] == ["C.1.1", "C.1.2"]
    assert clauses[0].title == "Geolocation Verification Capabilities"
    assert clauses[1].title == "Device and Application Integrity"
    assert "Device and Application Integrity" not in " ".join(it.text for it in clauses[0].items)


def test_scanned_image_only_pdf_uses_cross_platform_ocr():
    """Verify an image-only scanned PDF (zero text layer) is automatically OCR'd and parsed."""
    src = pymupdf.open()
    sp = src.new_page(width=612, height=792)
    sp.insert_text((60, 100), "CAPITULO I - DISPOSICOES GERAIS", fontsize=16)
    sp.insert_text((60, 145), "Art. 1. Os operadores devem manter registros auditaveis.", fontsize=14)
    sp.insert_text((60, 185), "Art. 2. E proibida a participacao de menores de dezoito anos.", fontsize=14)
    png_bytes = sp.get_pixmap(dpi=200).tobytes("png")
    src.close()

    scanned = pymupdf.open()
    page = scanned.new_page(width=612, height=792)
    page.insert_image(page.rect, stream=png_bytes)
    assert page.get_text("text").strip() == ""
    pdf_bytes = scanned.tobytes()
    scanned.close()

    doc = parse_document_bytes(pdf_bytes, filename="Ordinance_Scan_2026.pdf", doc_type_hint="auto")
    assert doc.parser_mode.startswith("offline_ocr")
    assert doc.stats.detected_format == "law_ordinance"
    assert doc.stats.total_clauses >= 2

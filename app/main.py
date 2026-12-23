from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles

from app.exporters.docx_exporter import generate_docx_bytes
from app.exporters.xlsx_exporter import generate_xlsx_bytes
from app.models import AIConfig, CheckoffDocument, ExportRequest
from app.parsers.ai_enhancer import enhance_document_with_ai
from app.parsers.pdf_parser import parse_document_bytes
from app.parsers.sample_data import load_sample_standard

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

app = FastAPI(
    title="Checkoff Studio — $0 Pilot",
    description="Convert Technical Standards, Laws, and Ordinances into native Microsoft Word (.docx) Checkoffs and SharePoint-ready Excel (.xlsx) trackers.",
    version="1.0.0",
)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def _safe_filename(name: str, ext: str) -> str:
    clean = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("_") or "Compliance_Checkoff"
    return f"{clean}.{ext}"


@app.get("/")
def index() -> FileResponse:
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.post("/api/sample", response_model=CheckoffDocument)
def api_sample() -> CheckoffDocument:
    return load_sample_standard()


@app.post("/api/parse", response_model=CheckoffDocument)
async def api_parse(
    file: UploadFile = File(...),
    doc_type: str = Form("auto"),
    ai_provider: str = Form("none"),
    ai_api_key: Optional[str] = Form(None),
    ai_model: Optional[str] = Form(None),
    ai_endpoint: Optional[str] = Form(None),
    translate_to_english: bool = Form(False),
) -> CheckoffDocument:
    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")

    filename = file.filename or "document.pdf"
    doc = parse_document_bytes(raw_bytes, filename=filename, doc_type_hint=doc_type)

    summary = [
        f"{ch.chapter_id}({sum(len(s.clauses) for s in ch.sections)}cl,inc={ch.included})"
        for ch in doc.chapters
    ]
    print(f"[PARSE] {filename} -> fmt={doc.stats.detected_format}, pages={doc.stats.total_pages}, chapters={summary}")

    if ai_provider != "none":
        ai_cfg = AIConfig(
            provider=ai_provider,  # type: ignore[arg-type]
            api_key=ai_api_key or None,
            model=ai_model or None,
            endpoint=ai_endpoint or None,
            translate_to_english=translate_to_english,
        )
        doc = enhance_document_with_ai(doc, ai_cfg)

    return doc


@app.post("/api/export/docx")
def api_export_docx(payload: ExportRequest) -> Response:
    docx_bytes = generate_docx_bytes(payload.document, logo_base64=payload.logo_base64)
    fname = _safe_filename(payload.document.metadata.title, "docx")
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@app.post("/api/export/xlsx")
def api_export_xlsx(payload: ExportRequest) -> Response:
    xlsx_bytes = generate_xlsx_bytes(payload.document)
    fname = _safe_filename(payload.document.metadata.title, "xlsx")
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@app.post("/api/export/json")
def api_export_json(payload: ExportRequest) -> Response:
    # Flat Power Automate / SharePoint List ready JSON payload
    rows = []
    doc = payload.document
    for ch in doc.chapters:
        if not ch.included:
            continue
        for sec in ch.sections:
            if not sec.included:
                continue
            for cl in sec.clauses:
                if not cl.included:
                    continue
                for it in cl.items:
                    if not it.included:
                        continue
                    rows.append(
                        {
                            "Checkoff_ID": doc.metadata.checkoff_id,
                            "Standard_Name": doc.metadata.standard_name,
                            "Chapter": f"{ch.chapter_id}: {ch.title}",
                            "Section": f"{sec.section_id} {sec.title}".strip(),
                            "Clause_ID": cl.clause_id,
                            "Clause_Title": cl.title,
                            "Item_Label": it.label,
                            "Requirement_Text": it.text,
                            "Row_Type": "Testable" if it.testable else it.level.upper(),
                            "Determination": None,
                            "Internal_Notes": "",
                            "Status": "Draft",
                        }
                    )

    export_obj = {
        "schema_version": "1.0",
        "target": "Microsoft_Power_Automate_SharePoint_List",
        "metadata": doc.metadata.model_dump(),
        "item_count": len(rows),
        "items": rows,
    }
    fname = _safe_filename(doc.metadata.title + "_PowerAutomate", "json")
    return Response(
        content=json.dumps(export_obj, indent=2, ensure_ascii=False).encode("utf-8"),
        media_type="application/json",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )

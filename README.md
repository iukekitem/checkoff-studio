# Checkoff Studio — $0 Automated Compliance Checkoff Generator

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-0.115%2B-009688?logo=fastapi&logoColor=white)
![Cost](https://img.shields.io/badge/Pilot%20Cost-%240.00-107C10)
![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows-0078D4)
![Microsoft 365](https://img.shields.io/badge/Outputs-Word%20.docx%20%7C%20Excel%20.xlsx%20%7C%20Power%20Automate%20JSON-2B579A)

**Checkoff Studio** is a zero-cost (`$0`), local, Microsoft-ready pilot web application that converts technical standards, laws, and regulatory ordinances (English, Portuguese, and Spanish) into **publication-grade Microsoft Word (`.docx`) Checkoffs**, **SharePoint-ready Excel (`.xlsx`) Trackers**, and **Power Automate JSON payloads**.

Built for compliance and test engineering teams operating in **Microsoft-only environments**, the pilot runs 100% locally with **zero licensing fees, zero API keys required, and zero cloud data leakage**, while mapping 1-to-1 to a full Microsoft 365 enterprise architecture (SharePoint + Power Automate + Azure OpenAI / Copilot Studio + Teams).

---

## Table of Contents

1. [Key Capabilities](#key-capabilities)
2. [Visual Walkthrough](#visual-walkthrough)
3. [System Architecture & Workflow](#system-architecture--workflow)
4. [How It Works Under the Hood](#how-it-works-under-the-hood)
5. [Examples](#examples)
6. [Quick Start (macOS & Windows)](#quick-start-macos--windows)
7. [API Reference](#api-reference)
8. [Project Structure](#project-structure)
9. [Enterprise Rollout: $0 Pilot → Microsoft 365](#enterprise-rollout-0-pilot--microsoft-365)
10. [Testing & Verification](#testing--verification)

---

## Key Capabilities

- **Verbatim Regulatory Fidelity (Zero Hallucinations):** Preserves exact clause identifiers (`2.2.1`, `6.10.1`, `A.2.3`, `C.3.8`, `Art. 1º`), verbatim regulatory text, hierarchical sub-items (`a)`, `b)`, `i.`, `ii.`, `iii.`), and `NOTE:` callouts—matching how compliance engineers author audit checkoffs.
- **Native Microsoft Word (`.docx`) Output:**
  - Genuine OOXML **Dropdown Content Controls (`<w:sdt>` / `<w:dropDownList>`)** displaying `Choose an item.` with selectable **`Pass`**, **`Fail`**, and **`N/A`** options directly inside Microsoft Word.
  - Dynamic `Page X of Y` Word fields (`PAGE` / `NUMPAGES`), running header grid (`ID`, `Approved By`, `Revision Date`, `Last Date Verified`, optional uploaded logo, maroon title banner), and controlled-document footer.
  - Complete Cover Page (`File Number`, `Item(s) Tested`, `Completed By`, `Reviewed By`, `PLEASE NOTE`, blue-header `Conformance Criteria`, dynamic `Tested against Requirements` chapter list, and `NOTE TO ENGINEER`), Contents page, vertically merged Clause ID tables, italicized `NOTE:` spans, and `Version History` table.
- **SharePoint-Ready Excel (`.xlsx`) & Power Automate JSON:**
  - Exports a clean flat table with Excel Data Validation dropdowns (`Pass,Fail,N/A`), frozen headers, auto-filters, and a `Summary_Metadata` sheet ready to import straight into **Microsoft Lists / SharePoint Lists**.
  - Exports a structured JSON payload ready for **Power Automate** and **Copilot Studio**.
- **Deep Multi-Format Parsing (`.docx`, `.pdf`, `.txt`, and Scanned Image PDFs):**
  - Reads Word `.docx` automatic XML numbering (`<w:outlineLvl>` and `word/numbering.xml`) for Chapters, Appendices, Sections, Clauses, and nested lists.
  - Reconstructs visual horizontal lines in Word-exported PDFs where tab-separated numbers (`2.2.1`, `a)`, `i.`) sit in separate PDF text blocks.
  - **Cross-Platform `$0` Offline OCR (`rapidocr-onnxruntime`):** Automatically detects scanned/image-only PDFs (e.g., official government gazettes) and OCRs them locally on both **macOS and Windows** with no external Tesseract install required.
- **4-Level Human-in-the-Loop Workbench:**
  - Expandable **Chapter / Appendix → Section / Subtitle → Clause → Sub-item (`a)`, `i.`, `ii.`)** selection tree with cascading checkboxes.
  - Explicit hierarchy columns (`Keep`, `Chapter / App.`, `Section / Subtitle`, `Clause`, `Item`, `Requirement Text`, `Determination`), instant search, inline text editing, and per-row dropdown toggles.
- **Built-In Executive Brief (`ⓘ How It Works & Guardrails`):**
  - One-click top-bar modal giving leadership a concise, plain-English overview of the 4-step workflow, every engine/model/API, and data-privacy guardrails.
- **Optional `$0` Hybrid AI Layer:**
  - Runs **100% offline (`$0`, no API key)** by default, with optional plug-in adapters for **Google Gemini Free Tier (`$0`)**, **Local Ollama (`$0` on-device)**, or **Microsoft Azure OpenAI** for unstructured prose cleanup and Portuguese/Spanish → English translation.

---

## Visual Walkthrough

### 1. Upload & Configuration Screen
Upload any technical standard, law, or ordinance (`.docx`, digital or scanned `.pdf`, `.txt`), optionally attach a custom logo for the Word header, or click **Load Sample Standard** for an instant 1-click demo.

![Upload & Configuration Screen](docs/images/upload-screen.png)

### 2. Human-in-the-Loop Checkoff Workbench
Review the parsed hierarchy with live KPIs (`Source Pages`, `Chapters`, `Clauses Selected`, `Pass/Fail/N/A Dropdowns`, `Parse Time`, and `$0.00` run cost). Expand the left **Scope & Clause Selector** down to individual `a)` / `i.` / `ii.` sub-items, edit any requirement text inline, toggle `Dropdown: ON/OFF`, and export to Word, Excel, or Power Automate JSON in one click.

![Checkoff Workbench with 4-Level Tree and Hierarchy Columns](docs/images/workbench-hierarchy.png)

### 3. Executive & Technical Brief (`ⓘ How It Works & Guardrails`)
Accessible from the top navigation bar at any time—explains the 4-step pipeline, each engine/model/API, data privacy, and testability guardrails in plain English for leadership presentations.

![How It Works & Guardrails Modal](docs/images/info-modal.png)

### 4. Microsoft 365 Production Blueprint
A built-in executive presentation tab mapping every component of the `$0` local pilot 1-to-1 to a 100% Microsoft 365 production stack (SharePoint, Power Automate, Azure OpenAI / Copilot Studio, Word Online, and Teams).

![Microsoft 365 Production Blueprint](docs/images/m365-blueprint.png)

---

## System Architecture & Workflow

```mermaid
flowchart LR
    A["Input Document<br/>.docx / .pdf / Scanned PDF / .txt"] --> B{"File & Layer<br/>Detection"}
    B -->|".docx"| C["OOXML Structure Parser<br/>(outlineLvl + numbering.xml)"]
    B -->|"Digital .pdf"| D["PyMuPDF Visual Line<br/>Reconstructor (Y-Coord Join)"]
    B -->|"Scanned .pdf"| E["Cross-Platform Offline OCR<br/>(RapidOCR / ONNX Runtime)"]
    C --> F["Hierarchy & Testability Engine<br/>(Chapters, Sections, Clauses, a/i/NOTE)"]
    D --> F
    E --> F
    F --> G{"Optional AI Layer<br/>($0 / Enterprise)"}
    G -->|"Default: Offline ($0)"| H["Unified Pydantic Schema"]
    G -->|"Gemini Free / Ollama / Azure OpenAI"| H
    H --> I["Human-in-the-Loop Workbench<br/>(4-Level Tree, Inline Edit, Filter)"]
    I --> J["Microsoft Word (.docx)<br/>Native Pass/Fail/N/A Dropdowns"]
    I --> K["Excel / SharePoint (.xlsx)<br/>Data Validation + Metadata"]
    I --> L["Power Automate (.json)<br/>SharePoint List Schema"]
```

---

## How It Works Under the Hood

### 1. Word `.docx` OOXML Parser (`app/parsers/pdf_parser.py`)
Microsoft Word stores automatic numbering (`Chapter 2:`, `2.2.1`, `a)`, `i.`) in XML metadata rather than plain paragraph text. `_extract_lines_from_docx()` inspects:
- **Outline Levels (`<w:outlineLvl>` & style inheritance):** Identifies `Heading 1` (Chapters & Appendices), `Heading 2` (Sections `2.2`, `C.3`), and `Heading 3+` (Clauses `2.2.1`, `C.3.8`).
- **`word/numbering.xml` (`<w:numPr>`, `w:numFmt`, `w:lvlText`):** Distinguishes `Chapter %1:` vs `Appendix %1:`, 2-level section numbering (`%1.%2`), 3-level clause numbering (`%1.%2.%3`), lowercase letter lists (`lowerLetter` → `a)`, `b)`), and lowercase Roman lists (`lowerRoman` → `i.`, `ii.`).
- **Bold Standalone Headings:** Catches custom Appendix clause headers so every requirement topic starts its own clean clause block.

### 2. Layout-Aware PDF Visual Line Reconstructor (`app/parsers/pdf_parser.py`)
Word-exported PDFs frequently place tab-separated labels (`2.2`, `2.2.1`, `a)`) in a separate PDF text block from their title or body text. `_reconstruct_visual_lines()`:
- Groups all spans whose vertical midpoints fall within `±3.5 pt` and sorts them left-to-right by `x0`.
- Strips repeating top/bottom running banners, page numbers, cover pages, and multi-page Table of Contents pages (including spaced dot-leaders `. . . 10`).
- Merges bare standalone labels and deduplicates accidental empty TOC chapters.

### 3. Cross-Platform `$0` Offline OCR (`app/parsers/ocr.py`)
When a PDF page yields fewer than 3 text lines and contains embedded images, `ocr_pdf_page()` lazily initializes **`rapidocr-onnxruntime`**:
- Renders the page at `200 DPI` via PyMuPDF and runs ONNX-accelerated OCR locally on CPU.
- Works identically on **macOS and Windows** via `pip install -r requirements.txt` with zero external OS binaries or admin privileges.
- Reconstructs horizontal lines from OCR bounding boxes and feeds them straight into the standard/ordinance parser.

### 4. Smart Testability Classification
- **`Chapter 1` (Introduction)** and **`Glossary`** are flagged `is_informational = True` and unchecked by default (can be toggled back on in 1 click).
- **`NOTE:`** callouts and informational **`General Statement`** paragraphs span full width in the exported Word table with no redundant dropdown.
- **Introductory stems** ending in `:` followed by `a)` / `i.` children suppress redundant stem dropdowns while assigning individual `Pass / Fail / N/A` dropdowns to every verifiable leaf requirement.

### 5. Native Microsoft Word OOXML Dropdowns (`app/exporters/docx_exporter.py`)
Each testable cell injects a standards-compliant WordprocessingML Structured Document Tag (`<w:sdt>`):

```xml
<w:sdt xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:sdtPr>
    <w:id w:val="100001"/>
    <w:showingPlcHdr/>
    <w:dropDownList>
      <w:listItem w:displayText="Choose an item." w:value="Choose an item."/>
      <w:listItem w:displayText="Pass" w:value="Pass"/>
      <w:listItem w:displayText="Fail" w:value="Fail"/>
      <w:listItem w:displayText="N/A" w:value="N/A"/>
    </w:dropDownList>
  </w:sdtPr>
  <w:sdtContent>
    <w:r><w:t>Choose an item.</w:t></w:r>
  </w:sdtContent>
</w:sdt>
```

---

## Examples

### Example 1: Hierarchical Technical Standard
Multi-chapter technical standards (`Chapter 1`–`6`, `Appendix A`–`C`, `2.2.1`, `a)`, `i.`, `NOTE:`) parse in under 1 second at `$0.00`, preserving exact verbatim text and clause numbers across every chapter and appendix.

### Example 2: Multilingual Law / Ordinance (Portuguese / Spanish / English)
Numbered regulatory texts are auto-detected and structured by `CAPÍTULO`, `Art. 1º`, `§ 1º`, and Roman incisos (`I -`, `II -`):

```text
CAPÍTULO I - DISPOSIÇÕES GERAIS
Art. 1º Os operadores de apostas de quota fixa deverão manter registros auditáveis de todas as transações financeiras.
§ 1º Os registros deverão ser armazenados por no mínimo 5 (cinco) anos.
I - Identificação única da aposta;
II - Data e hora da realização da aposta;
```

### Example 3: Power Automate / SharePoint List JSON Payload
Clicking **Power Automate JSON** exports a flat, SharePoint-ready schema:

```json
{
  "schema_version": "1.0",
  "target": "Microsoft_Power_Automate_SharePoint_List",
  "metadata": {
    "title": "STD-01 v2.0 Technical Compliance Checkoff",
    "checkoff_id": "STD-01-CHK",
    "standard_name": "STD-01: Technical Standard for Regulated Systems",
    "standard_version": "Version 2.0"
  },
  "item_count": 26,
  "items": [
    {
      "Checkoff_ID": "STD-01-CHK",
      "Chapter": "Chapter 2: Platform/System Requirements",
      "Section": "2.2 System Clock Requirements",
      "Clause_ID": "2.2.1",
      "Clause_Title": "System Clock",
      "Item_Label": "a)",
      "Requirement_Text": "Time stamping of all transactions, wagering events, and configuration changes related to the regulated functions of the system;",
      "Row_Type": "Testable",
      "Determination": null,
      "Internal_Notes": "",
      "Status": "Draft"
    }
  ]
}
```

---

## Quick Start (macOS & Windows)

### Prerequisites
- **Python 3.10+** (tested on Python 3.14) — no other system software required.

### macOS / Linux

```bash
git clone https://github.com/iukekitem/checkoff-studio.git
cd checkoff-studio

python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

python run.py
```

### Windows (PowerShell)

```powershell
git clone https://github.com/iukekitem/checkoff-studio.git
cd checkoff-studio

python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

python run.py
```

Your browser will automatically open **http://127.0.0.1:8000**.

---

## API Reference

| Method | Endpoint | Description |
|---|---|---|
| `GET` | `/` | Serves the Microsoft Fluent Checkoff Studio web UI |
| `POST` | `/api/sample` | Returns a pre-parsed sample technical standard `CheckoffDocument` for 1-click demos |
| `POST` | `/api/parse` | Parses an uploaded `.pdf`, `.docx`, or `.txt` (`file`, `doc_type`, optional `ai_provider`, `ai_api_key`, `ai_model`, `ai_endpoint`, `translate_to_english`) |
| `POST` | `/api/export/docx` | Streams a formatted Microsoft Word `.docx` checkoff with native `Pass/Fail/N/A` dropdowns |
| `POST` | `/api/export/xlsx` | Streams a SharePoint-ready Excel `.xlsx` workbook with Data Validation dropdowns |
| `POST` | `/api/export/json` | Streams a flat JSON payload for Microsoft Power Automate / SharePoint Lists |

---

## Project Structure

```text
checkoff-studio/
├── app/
│   ├── main.py                      # FastAPI application & REST/export endpoints
│   ├── models.py                    # Pydantic schema (CheckoffDocument, AIConfig, ExportRequest)
│   ├── parsers/
│   │   ├── pdf_parser.py            # .docx OOXML parser, PyMuPDF visual-line parser & law parser
│   │   ├── ocr.py                   # Cross-platform $0 offline OCR (rapidocr-onnxruntime)
│   │   ├── ai_enhancer.py           # Optional Gemini Free / Ollama / Azure OpenAI adapter
│   │   └── sample_data.py           # Built-in sample technical standard
│   ├── exporters/
│   │   ├── docx_exporter.py         # Native Word (.docx) generator with <w:sdt> dropdowns
│   │   └── xlsx_exporter.py         # SharePoint-ready Excel (.xlsx) generator
│   └── static/
│       ├── index.html               # Microsoft Fluent single-page web app + Executive Info Modal
│       ├── styles.css               # Fluent UI styling & responsive layout
│       └── app.js                   # 4-level selector tree, inline editor & export client
├── docs/
│   └── images/                      # README UI screenshots
├── tests/
│   └── test_pipeline.py             # 10 automated end-to-end & unit tests
├── pytest.ini
├── requirements.txt
├── run.py                           # One-command local launcher
└── README.md
```

---

## Enterprise Rollout: $0 Pilot → Microsoft 365

| Pipeline Stage | Phase 1: This `$0` Pilot | Phase 2: 100% Microsoft 365 Production |
|---|---|---|
| **Document Ingestion** | Drag-and-drop `.docx` / `.pdf` upload | SharePoint Document Library Trigger (`When a file is created`) |
| **Parsing & OCR** | PyMuPDF + OOXML Parser + Local RapidOCR | Azure AI Document Intelligence + Python Azure Function |
| **AI Structuring / Translation** | Optional Gemini Free / Ollama / Azure OpenAI | Microsoft Azure OpenAI / Copilot Studio |
| **Human Review Gate** | Local Checkoff Workbench (4-level tree + inline edit) | Staging SharePoint List (`Status = Draft`) + Teams Adaptive Card Approval |
| **Checkoff Output** | Native Word `.docx` (`Pass/Fail/N/A` dropdowns) | Word Online (Business) Connector → SharePoint Master Library |
| **Audit Tracking** | Excel `.xlsx` + Power Automate JSON | SharePoint Lists + Power BI Compliance Dashboard |

### Roadmap: Automated Checkoff Updates & Regulatory Diffing
Because day-to-day compliance work frequently involves **updating existing checkoffs** when standards revise or new ordinances pass, the next milestone adds a **Compare & Update** workflow:
1. Upload an **existing Word Checkoff (`.docx`)** alongside a **new Standard revision or Ordinance**.
2. Automatically diff matching clauses (`Added`, `Modified`, `Removed`) or semantically map new ordinance articles to affected checkoff clauses via Azure OpenAI / Copilot Studio.
3. Review & approve tracked changes and export an updated `.docx` with an auto-appended **Version History** entry.

---

## Testing & Verification

Run the full automated test suite (covering technical standard parsing, Portuguese ordinance parsing, tabbed-PDF visual line reconstruction, `.docx` auto-numbered Headings 1–3 & Appendix bold headings, scanned image-only PDF OCR, native Word `<w:sdt>` dropdown OOXML verification, Excel Data Validation, and FastAPI endpoints):

```bash
.venv/bin/pytest -v
```

All **10/10 automated tests** pass locally in ~2 seconds.

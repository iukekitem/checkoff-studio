from __future__ import annotations

import re
from typing import Optional

import numpy as np
import pymupdf

_OCR_ENGINE = None


def _get_ocr_engine():
    """Lazy-load RapidOCR (cross-platform ONNX Runtime: works identically on macOS & Windows)."""
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from rapidocr_onnxruntime import RapidOCR

        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def ocr_pdf_page(page: pymupdf.Page, dpi: int = 200) -> list[tuple[str, bool]]:
    """
    Render a scanned PDF page to an RGB image and run cross-platform offline OCR.
    Groups OCR boxes into visual horizontal lines and returns (line_text, is_para_gap).
    """
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)

    engine = _get_ocr_engine()
    result, _elapse = engine(img)
    if not result:
        return []

    # Each item in result: [box_4pts, text, score]
    boxes: list[tuple[float, float, float, float, str]] = []
    for item in result:
        pts, txt, score = item[0], item[1], float(item[2])
        if score < 0.45 or not txt or not txt.strip():
            continue
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
        boxes.append((x0, y0, x1, y1, txt.strip()))

    if not boxes:
        return []

    # Group OCR boxes into visual lines by vertical midpoint
    boxes.sort(key=lambda b: ((b[1] + b[3]) / 2.0, b[0]))
    rows: list[list[tuple[float, float, float, float, str]]] = []
    row_ymids: list[float] = []

    for box in boxes:
        ymid = (box[1] + box[3]) / 2.0
        box_h = max(10.0, box[3] - box[1])
        tol = max(8.0, box_h * 0.55)
        if rows and abs(ymid - row_ymids[-1]) <= tol:
            rows[-1].append(box)
            row_ymids[-1] = sum((b[1] + b[3]) / 2.0 for b in rows[-1]) / len(rows[-1])
        else:
            rows.append([box])
            row_ymids.append(ymid)

    visual_lines: list[tuple[str, bool]] = []
    prev_y1: Optional[float] = None
    prev_h: float = 20.0

    for row in rows:
        row.sort(key=lambda b: b[0])
        y0 = min(b[1] for b in row)
        y1 = max(b[3] for b in row)
        row_h = max(10.0, y1 - y0)
        text = re.sub(r"\s+", " ", " ".join(b[4] for b in row)).strip()
        if not text:
            continue
        is_gap = prev_y1 is not None and (y0 - prev_y1) > max(prev_h * 0.85, 16.0)
        visual_lines.append((text, is_gap))
        prev_y1 = y1
        prev_h = row_h

    return visual_lines

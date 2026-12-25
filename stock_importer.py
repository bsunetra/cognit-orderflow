"""Smart Stock Importer for Cognit OrderFlow (Excel, CSV, PDF tables + Zero-RAM Cloud OCR / Local OCR)."""
import base64
import csv
import gc
import io
import json
import os
import re
import urllib.parse
import urllib.request
from difflib import SequenceMatcher
import openpyxl

NOISE_WORDS = {
    "total", "subtotal", "grand total", "gst", "cgst", "sgst", "igst", "tax",
    "invoice", "bill", "date", "amount", "rate", "price", "mrp", "hsn", "sac",
    "phone", "mobile", "address", "gstin", "page", "signature", "authorized",
    "sl no", "s.no", "sr no", "product name", "item name", "description", "quantity",
}

UNIT_RE = re.compile(
    r"\b(\d+(?:\.\d+)?)\s*(kgs?|kilos?|packs?|packets?|pkts?|box(?:es)?|cartons?|ctns?|pcs|pieces|nos|units?)?\b",
    re.I,
)

UNIT_NORM = {
    "kg": "kg", "kgs": "kg", "kilo": "kg", "kilos": "kg",
    "pack": "packs", "packs": "packs", "packet": "packs", "packets": "packs", "pkt": "packs", "pkts": "packs",
    "box": "box", "boxes": "box",
    "carton": "carton", "cartons": "carton", "ctn": "carton", "ctns": "carton",
    "pc": "pcs", "pcs": "pcs", "piece": "pcs", "pieces": "pcs", "nos": "pcs",
}

_ocr_engine = None


def _get_local_ocr():
    global _ocr_engine
    if _ocr_engine is not None:
        return _ocr_engine
    try:
        from rapidocr_onnxruntime import RapidOCR

        _ocr_engine = RapidOCR()
        return _ocr_engine
    except Exception:
        return None


def _cloud_ocr_lines(file_bytes: bytes, mime_type: str = "image/png") -> tuple[list[str], str]:
    """Zero-RAM Cloud OCR via OCR.space API (free tier: 25,000 req/mo, works on 512MB Render free tier)."""
    api_key = os.environ.get("OCR_SPACE_API_KEY", "helloworld").strip()
    if not api_key:
        return [], "No OCR_SPACE_API_KEY configured."
    try:
        b64 = base64.b64encode(file_bytes).decode("ascii")
        payload = urllib.parse.urlencode(
            {
                "apikey": api_key,
                "base64Image": f"data:{mime_type};base64,{b64}",
                "language": "eng",
                "isTable": "true",
                "OCREngine": "2",
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            "https://api.ocr.space/parse/image",
            data=payload,
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="replace"))
        if data.get("IsErroredOnProcessing"):
            err = data.get("ErrorMessage") or "Cloud OCR processing error."
            return [], str(err)
        lines = []
        for parsed in data.get("ParsedResults") or []:
            txt = parsed.get("ParsedText") or ""
            for ln in txt.splitlines():
                ln = ln.strip()
                if ln:
                    lines.append(ln)
        return lines, ""
    except Exception as exc:
        return [], f"Cloud OCR unavailable ({exc})"


def _local_ocr_lines(img_bytes: bytes) -> list[str]:
    ocr = _get_local_ocr()
    if ocr is None:
        return []
    result, _ = ocr(img_bytes)
    if not result:
        return []
    boxes = []
    for box, text, _score in result:
        y_center = sum(pt[1] for pt in box) / 4.0
        x_left = min(pt[0] for pt in box)
        boxes.append((y_center, x_left, text.strip()))
    boxes.sort(key=lambda b: (b[0], b[1]))

    lines = []
    current_line = []
    last_y = None
    for y, x, txt in boxes:
        if last_y is None or abs(y - last_y) <= 18:
            current_line.append((x, txt))
            last_y = y if last_y is None else (last_y + y) / 2.0
        else:
            current_line.sort(key=lambda item: item[0])
            lines.append(" ".join(t for _, t in current_line))
            current_line = [(x, txt)]
            last_y = y
    if current_line:
        current_line.sort(key=lambda item: item[0])
        lines.append(" ".join(t for _, t in current_line))
    return lines


def _run_ocr(file_bytes: bytes, mime_type: str = "image/png") -> tuple[list[str], str]:
    """Use zero-RAM Cloud OCR on Render/cloud (avoids 512MB OOM), with local RapidOCR fallback."""
    on_render = bool(os.environ.get("RENDER") or os.environ.get("OCR_SPACE_API_KEY"))
    if on_render:
        lines, err = _cloud_ocr_lines(file_bytes, mime_type=mime_type)
        if lines:
            return lines, ""
        # Fallback to local OCR only if cloud fails
        local = _local_ocr_lines(file_bytes)
        if local:
            return local, ""
        return [], err or "OCR could not extract text."
    else:
        local = _local_ocr_lines(file_bytes)
        if local:
            return local, ""
        return _cloud_ocr_lines(file_bytes, mime_type=mime_type)


def _norm_words(text: str) -> list[str]:
    cleaned = re.sub(r"[^a-z0-9\s]+", " ", text.lower())
    out = [w[:-1] if len(w) > 3 and w.endswith("s") else w for w in cleaned.split()]
    return [w for w in out if len(w) > 1]


def _match_existing(raw_name: str, existing_products: list[dict]):
    q_low = raw_name.strip().lower()
    q_words = _norm_words(raw_name)
    if not q_words:
        return None

    best = None
    best_score = 0.0
    for p in existing_products:
        p_low = p["name"].strip().lower()
        if q_low == p_low:
            return p
        p_words = _norm_words(p["name"])
        if p_words and sorted(q_words) == sorted(p_words):
            return p
        ratio = SequenceMatcher(None, q_low, p_low).ratio()
        word_overlap = (
            sum(1 for w in q_words if any(SequenceMatcher(None, w, pw).ratio() >= 0.85 for pw in p_words))
            / max(len(q_words), len(p_words))
            if p_words
            else 0.0
        )
        score = max(ratio, word_overlap)
        if score > best_score:
            best_score = score
            best = p

    return best if best_score >= 0.78 else None


def _parse_qty_unit(val, default_unit: str = "kg"):
    if val is None:
        return None, default_unit
    if isinstance(val, (int, float)):
        return float(val), default_unit
    text = str(val).strip()
    m = UNIT_RE.search(text)
    if not m:
        return None, default_unit
    qty = float(m.group(1))
    raw_u = (m.group(2) or "").lower()
    unit = UNIT_NORM.get(raw_u, default_unit)
    return qty, unit


def _is_noise(name: str) -> bool:
    low = name.strip().lower()
    if len(low) < 2 or not re.search(r"[a-z]", low):
        return True
    if low in NOISE_WORDS:
        return True
    for nw in ("grand total", "sub total", "subtotal", "invoice no", "gstin", "bill to", "ship to", "tax invoice"):
        if nw in low:
            return True
    return False


def _extract_from_tabular_rows(rows: list[list], default_unit: str):
    cleaned_rows = [
        [c for c in r] for r in rows if any(c is not None and str(c).strip() != "" for c in r)
    ]
    if not cleaned_rows:
        return []

    name_col = qty_col = unit_col = cat_col = None
    start_idx = 0

    for idx, row in enumerate(cleaned_rows[:6]):
        headers = [str(c or "").strip().lower() for c in row]
        for ci, h in enumerate(headers):
            if any(k in h for k in ("product", "item", "description", "particular", "material", "name")):
                if name_col is None and "client" not in h and "customer" not in h:
                    name_col = ci
            elif any(k in h for k in ("qty", "quantity", "stock", "count", "packs", "boxes", "weight", "nos")):
                if qty_col is None:
                    qty_col = ci
            elif any(k in h for k in ("unit", "uom")):
                if unit_col is None:
                    unit_col = ci
            elif "cat" in h:
                if cat_col is None:
                    cat_col = ci
        if name_col is not None and qty_col is not None:
            start_idx = idx + 1
            break

    extracted = []
    for row in cleaned_rows[start_idx:]:
        if name_col is not None and qty_col is not None:
            raw_name = str(row[name_col] if name_col < len(row) else "").strip()
            raw_qty = row[qty_col] if qty_col < len(row) else None
            raw_unit = str(row[unit_col] if (unit_col is not None and unit_col < len(row)) else "").strip().lower()
            raw_cat = str(row[cat_col] if (cat_col is not None and cat_col < len(row)) else "").strip()
            qty, unit = _parse_qty_unit(raw_qty, UNIT_NORM.get(raw_unit, default_unit))
            if raw_name and qty is not None and qty > 0 and not _is_noise(raw_name):
                extracted.append((raw_name, qty, unit, raw_cat or "General"))
        else:
            text_cells = []
            num_val = None
            unit_val = default_unit
            for cell in row:
                if cell is None:
                    continue
                s = str(cell).strip()
                if not s:
                    continue
                if isinstance(cell, (int, float)) or re.fullmatch(r"\d+(?:\.\d+)?(?:\s*[a-zA-Z]+)?", s):
                    q, u = _parse_qty_unit(cell, default_unit)
                    if q is not None and q > 0 and text_cells and num_val is None:
                        num_val = q
                        unit_val = u
                elif re.search(r"[a-zA-Z]{2,}", s):
                    text_cells.append(s)
            if text_cells and num_val is not None and not _is_noise(text_cells[0]):
                extracted.append((text_cells[0], num_val, unit_val, "General"))

    return extracted


def _extract_from_text_lines(lines: list[str], default_unit: str):
    extracted = []
    for raw_line in lines:
        line = re.sub(r"\s+", " ", raw_line).strip()
        if len(line) < 3:
            continue
        line = re.sub(r"^\s*\d{1,3}[.)]\s+", "", line)
        if _is_noise(line):
            continue
        matches = list(UNIT_RE.finditer(line))
        if not matches:
            continue
        chosen = next((m for m in matches if m.group(2)), None)
        if not chosen:
            for m in reversed(matches):
                val = float(m.group(1))
                if 0 < val <= 5000:
                    chosen = m
                    break
        if not chosen:
            continue

        qty = float(chosen.group(1))
        if qty <= 0:
            continue
        raw_u = (chosen.group(2) or "").lower()
        unit = UNIT_NORM.get(raw_u, default_unit)

        name_part = (line[: chosen.start()] + " " + line[chosen.end() :]).strip()
        name_part = re.sub(r"\b(?:rs\.?|inr|₹)\s*\d+(?:[.,]\d+)?", "", name_part, flags=re.I)
        name_part = re.sub(r"\b\d+(?:\.\d+)?\b", "", name_part)
        name_part = re.sub(r"^[\s\-:|•*]+|[\s\-:|•*]+$", "", name_part)
        name_part = re.sub(r"\s+", " ", name_part).strip()

        if len(name_part) >= 3 and not _is_noise(name_part):
            extracted.append((name_part, qty, unit, "General"))

    return extracted


def _pdf_visual_lines(page) -> list[str]:
    """Group PDF words by visual Y coordinate so multi-column invoice rows stay on one line."""
    words = page.get_text("words")
    if not words:
        return []
    # words items: (x0, y0, x1, y1, word, block_no, line_no, word_no)
    words.sort(key=lambda w: (round(w[1] / 5) * 5, w[0]))
    lines = []
    cur = []
    last_y = None
    for w in words:
        y = (w[1] + w[3]) / 2.0
        if last_y is None or abs(y - last_y) <= 8:
            cur.append((w[0], w[4]))
            last_y = y if last_y is None else (last_y + y) / 2.0
        else:
            cur.sort(key=lambda item: item[0])
            lines.append(" ".join(t for _, t in cur))
            cur = [(w[0], w[4])]
            last_y = y
    if cur:
        cur.sort(key=lambda item: item[0])
        lines.append(" ".join(t for _, t in cur))
    return lines


def extract_stock_items(
    file_bytes: bytes,
    filename: str,
    existing_products: list[dict],
    default_unit: str = "kg",
) -> dict:
    """Parse an uploaded Excel, CSV, PDF (tables, visual text, or OCR), or image into stock updates."""
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""
    ocr_used = False
    warnings = []
    raw_items = []

    if ext in ("xlsx", "xlsm"):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            raw_items.extend(_extract_from_tabular_rows(rows, default_unit))
    elif ext == "csv":
        text = file_bytes.decode("utf-8-sig", errors="replace")
        rows = list(csv.reader(io.StringIO(text)))
        raw_items.extend(_extract_from_tabular_rows(rows, default_unit))
    elif ext == "pdf":
        try:
            import pymupdf

            doc = pymupdf.open(stream=file_bytes, filetype="pdf")
            for page in doc:
                # 1. Try structured PDF tables first
                page_found = []
                try:
                    tabs = page.find_tables()
                    for t in tabs.tables:
                        page_found.extend(_extract_from_tabular_rows(t.extract(), default_unit))
                except Exception:
                    pass

                if page_found:
                    raw_items.extend(page_found)
                    continue

                # 2. Try visual row-grouped text (handles multi-column PDFs cleanly)
                vis_lines = _pdf_visual_lines(page)
                if len(" ".join(vis_lines)) >= 25:
                    raw_items.extend(_extract_from_text_lines(vis_lines, default_unit))
                else:
                    # 3. Scanned PDF page -> render at 150 DPI and run OCR
                    pix = page.get_pixmap(dpi=150)
                    png_bytes = pix.tobytes("png")
                    del pix
                    ocr_lines, err = _run_ocr(png_bytes, mime_type="image/png")
                    del png_bytes
                    gc.collect()
                    if ocr_lines:
                        ocr_used = True
                        raw_items.extend(_extract_from_text_lines(ocr_lines, default_unit))
                    else:
                        warnings.append(err or "Scanned PDF page detected, but OCR could not read text.")
            doc.close()
        except ImportError:
            from pypdf import PdfReader

            reader = PdfReader(io.BytesIO(file_bytes))
            for page in reader.pages:
                txt = (page.extract_text() or "").strip()
                if txt:
                    raw_items.extend(_extract_from_text_lines(txt.splitlines(), default_unit))
                else:
                    warnings.append("Scanned PDF page detected; OCR requires PyMuPDF.")
    elif ext in ("png", "jpg", "jpeg", "webp"):
        mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
        ocr_lines, err = _run_ocr(file_bytes, mime_type=mime)
        ocr_used = True
        if not ocr_lines:
            warnings.append(err or "OCR could not detect text in this image.")
        raw_items.extend(_extract_from_text_lines(ocr_lines, default_unit))
    else:
        warnings.append(f"Unsupported file format '.{ext}'. Please upload .xlsx, .csv, .pdf, or an image.")

    results = []
    seen_existing = {}
    for raw_name, qty, unit, cat in raw_items:
        matched = _match_existing(raw_name, existing_products)
        if matched:
            pid = matched["id"]
            if pid in seen_existing:
                seen_existing[pid]["qty"] += qty
                continue
            item = {
                "status": "existing",
                "matched_id": pid,
                "name": matched["name"],
                "raw_name": raw_name,
                "current_stock": float(matched["stock_qty"] or 0),
                "qty": qty,
                "unit": matched["unit"] or unit,
                "category": matched["category"] or cat,
                "mode": "add",
            }
            seen_existing[pid] = item
            results.append(item)
        else:
            results.append(
                {
                    "status": "new",
                    "matched_id": None,
                    "name": raw_name,
                    "raw_name": raw_name,
                    "current_stock": 0.0,
                    "qty": qty,
                    "unit": unit,
                    "category": cat,
                    "mode": "create",
                }
            )

    return {"items": results, "ocr_used": ocr_used, "warnings": warnings}

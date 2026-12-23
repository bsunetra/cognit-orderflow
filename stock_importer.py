"""Smart Stock Importer for Cognit OrderFlow (Excel, CSV, PDF + OCR, Images)."""
import csv
import io
import re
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


def _get_ocr():
    global _ocr_engine
    if _ocr_engine is not None:
        return _ocr_engine
    try:
        from rapidocr_onnxruntime import RapidOCR
        _ocr_engine = RapidOCR()
        return _ocr_engine
    except Exception:
        return None


def _norm_words(text: str) -> list[str]:
    cleaned = re.sub(r"[^a-z0-9\s]+", " ", text.lower())
    out = [w[:-1] if len(w) > 3 and w.endswith("s") else w for w in cleaned.split()]
    return [w for w in out if len(w) > 1]


def _match_existing(raw_name: str, existing_products: list[dict]):
    """Find best matching existing product in the business catalog."""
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
    """Detect product & quantity columns from Excel/CSV rows."""
    cleaned_rows = [
        [c for c in r] for r in rows if any(c is not None and str(c).strip() != "" for c in r)
    ]
    if not cleaned_rows:
        return []

    name_col = qty_col = unit_col = cat_col = None
    start_idx = 0

    # Check first 5 rows for header names
    for idx, row in enumerate(cleaned_rows[:5]):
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
            # Fallback: pick first text cell as name and first numeric cell after it as quantity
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
    """Parse free-form PDF or OCR text lines into (product_name, qty, unit, category)."""
    extracted = []
    for raw_line in lines:
        line = re.sub(r"\s+", " ", raw_line).strip()
        if len(line) < 3:
            continue
        # Strip leading serial numbers like "1." or "12)"
        line = re.sub(r"^\s*\d{1,3}[.)]\s+", "", line)
        if _is_noise(line):
            continue
        matches = list(UNIT_RE.finditer(line))
        if not matches:
            continue
        # Prefer match that has an explicit unit; otherwise pick the last reasonable quantity (< 10000)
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
        # Strip leftover currency / punctuation / trailing numbers (rates, amounts)
        name_part = re.sub(r"\b(?:rs\.?|inr|₹)\s*\d+(?:[.,]\d+)?", "", name_part, flags=re.I)
        name_part = re.sub(r"\b\d+(?:\.\d+)?\b", "", name_part)
        name_part = re.sub(r"^[\s\-:|•*]+|[\s\-:|•*]+$", "", name_part)
        name_part = re.sub(r"\s+", " ", name_part).strip()

        if len(name_part) >= 3 and not _is_noise(name_part):
            extracted.append((name_part, qty, unit, "General"))

    return extracted


def _ocr_image_bytes(img_bytes: bytes) -> list[str]:
    ocr = _get_ocr()
    if ocr is None:
        return []
    result, _ = ocr(img_bytes)
    if not result:
        return []
    # Group OCR boxes into visual lines by vertical Y coordinate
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


def extract_stock_items(
    file_bytes: bytes,
    filename: str,
    existing_products: list[dict],
    default_unit: str = "kg",
) -> dict:
    """Parse an uploaded Excel, CSV, PDF (text or scanned OCR), or image into stock updates."""
    ext = (filename.rsplit(".", 1)[-1].lower() if "." in filename else "")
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
        all_lines = []
        try:
            import pymupdf

            doc = pymupdf.open(stream=file_bytes, filetype="pdf")
            for page in doc:
                txt = page.get_text("text").strip()
                if len(txt) >= 25:
                    all_lines.extend(txt.splitlines())
                else:
                    # Scanned PDF page -> render to PNG and run OCR
                    pix = page.get_pixmap(dpi=200)
                    ocr_lines = _ocr_image_bytes(pix.tobytes("png"))
                    if ocr_lines:
                        ocr_used = True
                        all_lines.extend(ocr_lines)
                    else:
                        warnings.append("Scanned PDF page detected, but OCR could not read text.")
            doc.close()
        except ImportError:
            from pypdf import PdfReader

            reader = PdfReader(io.BytesIO(file_bytes))
            for page in reader.pages:
                txt = (page.extract_text() or "").strip()
                if txt:
                    all_lines.extend(txt.splitlines())
                else:
                    warnings.append("Scanned PDF page detected; install PyMuPDF + RapidOCR for OCR.")
        raw_items.extend(_extract_from_text_lines(all_lines, default_unit))
    elif ext in ("png", "jpg", "jpeg", "webp"):
        ocr_lines = _ocr_image_bytes(file_bytes)
        ocr_used = True
        if not ocr_lines:
            warnings.append("OCR could not detect text in this image.")
        raw_items.extend(_extract_from_text_lines(ocr_lines, default_unit))
    else:
        warnings.append(f"Unsupported file format '.{ext}'. Please upload .xlsx, .csv, .pdf, or an image.")

    # Match against existing catalog and aggregate duplicate product mentions in the same file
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
                "mode": "add",  # default: add incoming stock to existing stock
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

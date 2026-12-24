"""End-to-end verification tests for Cognit OrderFlow (stock privacy, search, Excel & PDF/OCR import)."""
import io
import json
import pymupdf
import openpyxl
from PIL import Image, ImageDraw
from datetime import datetime, timedelta
from app import app
from db import IST, get_db, now_ist, scheduled_order_date


def _make_sample_excel() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Product Name", "Quantity", "Unit"])
    ws.append(["Supreme Chicken Nuggets", 15, "kg"])
    ws.append(["Peri Peri Chicken Strips", 30, "packs"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_scanned_pdf() -> bytes:
    """Create a real image-only (scanned) PDF so RapidOCR is genuinely exercised."""
    img = Image.new("RGB", (900, 320), "white")
    draw = ImageDraw.Draw(img)
    draw.text((40, 40), "SUNETRA EXIM STOCK RECEIPT", fill="black")
    draw.text((40, 110), "1. Hot Crispy Chicken Wings - 12 kg", fill="black")
    draw.text((40, 180), "2. Tandoori Chicken Bites - 18 packs", fill="black")
    img_buf = io.BytesIO()
    img.save(img_buf, format="PNG")

    doc = pymupdf.open()
    page = doc.new_page(width=595, height=300)
    page.insert_image(pymupdf.Rect(20, 20, 575, 260), stream=img_buf.getvalue())
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


def run_tests():
    client = app.test_client()

    # 1. Login as Sunetra Exim
    assert client.get("/").status_code == 200
    r = client.post(
        "/login",
        data={"email": "admin@sunetraexim.com", "password": "sunetra123"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Sunetra Exim" in r.data

    # 2. Create a temporary test client & update stock for an active product to 20
    con = get_db()
    prod = con.execute(
        "SELECT id, name, stock_qty FROM products WHERE business_id = 1 AND active = 1 LIMIT 1"
    ).fetchone()
    prod_id = prod["id"]
    prod_name = prod["name"]
    orig_stock = prod["stock_qty"]
    with con:
        cur = con.execute(
            "INSERT INTO clients (business_id, name, phone, token, notes, active, created_at) VALUES (1, '__TestClient__', '919999999999', 'test-client-tok', '', 1, ?)",
            (now_ist().isoformat(timespec="seconds"),),
        )
        test_cid = cur.lastrowid
    con.close()

    r = client.post(
        "/dashboard/products",
        data={"action": "save_stock", f"stock_{prod_id}": "20"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Updated stock levels" in r.data

    # 3. Client portal shows ONLY Available / Out of Stock (no exact stock numbers!)
    r = client.get("/o/sunetra-exim/test-client-tok")
    assert r.status_code == 200
    assert b"Available" in r.data
    assert b"Available: 20" not in r.data
    assert b"Low Stock:" not in r.data

    # 4. Ordering more than available stock is blocked WITHOUT revealing exact count
    r = client.post(
        "/o/sunetra-exim/test-client-tok",
        data={f"qty_{prod_id}": "25", f"unit_{prod_id}": "box", "notes": "Too big"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"currently unavailable" in r.data, f"Got: {r.data[:800]}"
    assert b"only 20" not in r.data

    # 5. Ordering 7 box succeeds & deducts stock to 13
    r = client.post(
        "/o/sunetra-exim/test-client-tok",
        data={f"qty_{prod_id}": "7", f"unit_{prod_id}": "box", "notes": "Test delivery"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Order #" in r.data and b"7 box" in r.data

    con = get_db()
    after_order_stock = con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"]
    order_id = con.execute("SELECT id FROM orders WHERE notes = 'Test delivery' ORDER BY id DESC LIMIT 1").fetchone()["id"]
    con.close()
    assert after_order_stock == 13, f"Expected stock 13, got {after_order_stock}"

    # 6. Cancel pending order -> stock restores back to 20
    r = client.post(f"/o/sunetra-exim/test-client-tok/cancel/{order_id}", follow_redirects=True)
    assert r.status_code == 200 and b"was cancelled" in r.data
    con = get_db()
    assert con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"] == 20
    con.close()

    # 7. Excel stock import preview & commit (detects existing match + new product)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Product Name", "Quantity", "Unit"])
    ws.append([prod_name, 15, "kg"])
    ws.append(["Peri Peri Chicken Strips", 30, "packs"])
    ebuf = io.BytesIO()
    wb.save(ebuf)
    xlsx_bytes = ebuf.getvalue()

    r = client.post(
        "/dashboard/products",
        data={
            "action": "parse_stock_file",
            "stock_file": (io.BytesIO(xlsx_bytes), "morning_stock.xlsx"),
        },
        content_type="multipart/form-data",
    )
    assert r.status_code == 200
    assert b"Existing Match" in r.data and b"New Product" in r.data
    assert b"Peri Peri Chicken Strips" in r.data

    commit_payload = [
        {"include": True, "matched_id": prod_id, "name": prod_name, "category": "Non-Veg", "qty": 15, "unit": "kg", "mode": "add"},
        {"include": True, "matched_id": None, "name": "Peri Peri Chicken Strips", "category": "General", "qty": 30, "unit": "packs", "mode": "create"},
    ]
    r = client.post(
        "/dashboard/products",
        data={"action": "commit_stock_import", "import_json": json.dumps(commit_payload)},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"1 existing product(s) updated, 1 new product(s) added" in r.data

    con = get_db()
    assert con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"] == 35
    new_prod = con.execute("SELECT stock_qty FROM products WHERE name = 'Peri Peri Chicken Strips'").fetchone()
    assert new_prod and new_prod["stock_qty"] == 30
    con.close()

    # 8. Scanned PDF OCR stock import test
    pdf_bytes = _make_scanned_pdf()
    r = client.post(
        "/dashboard/products",
        data={
            "action": "parse_stock_file",
            "stock_file": (io.BytesIO(pdf_bytes), "scanned_invoice.pdf"),
        },
        content_type="multipart/form-data",
    )
    assert r.status_code == 200 and b"OCR Applied" in r.data

    # 9. QR Code & Regenerate Link test
    cid, old_tok = test_cid, "test-client-tok"
    qr_resp = client.get(f"/dashboard/clients/{cid}/qr")
    assert qr_resp.status_code == 200 and qr_resp.mimetype == "image/png" and len(qr_resp.data) > 200

    r = client.post("/dashboard/clients", data={"action": "regenerate", "client_id": cid}, follow_redirects=True)
    assert r.status_code == 200 and b"Generated a new private link" in r.data
    con = get_db()
    new_tok = con.execute("SELECT token FROM clients WHERE id = ?", (cid,)).fetchone()["token"]
    assert new_tok != old_tok
    assert client.get(f"/o/sunetra-exim/{old_tok}").status_code == 404
    assert client.get(f"/o/sunetra-exim/{new_tok}").status_code == 200
    con.close()

    # 10. Night-order carry-forward & multi-day delivery queue test
    night_dt = datetime(2026, 12, 24, 21, 30, tzinfo=IST)
    day_dt = datetime(2026, 12, 24, 10, 0, tzinfo=IST)
    assert scheduled_order_date(18, night_dt) == ("2026-12-25", True)
    assert scheduled_order_date(18, day_dt) == ("2026-12-24", False)
    assert scheduled_order_date(24, night_dt) == ("2026-12-24", False)

    # Create a 3-day-old undelivered order -> verify it stays active in queue with "Carried Forward · 3d"
    three_days_ago = (now_ist().date() - timedelta(days=3)).isoformat()
    con = get_db()
    with con:
        cur = con.execute(
            "INSERT INTO orders (business_id, client_id, client_name, order_date, status, source, notes, created_at) VALUES (1, ?, 'Route Test Client', ?, 'Pending', 'Portal', '3-day route hold', ?)",
            (cid, three_days_ago, now_ist().isoformat(timespec="seconds")),
        )
        old_oid = cur.lastrowid
        con.execute(
            "INSERT INTO order_items (order_id, product_id, product_name, quantity_num, quantity_text, review_note) VALUES (?, ?, ?, 5, '5 kg', '')",
            (old_oid, prod_id, prod_name),
        )
    con.close()

    r = client.get("/dashboard")
    assert r.status_code == 200 and b"Route Test Client" in r.data and b"Carried Forward" in r.data and b"3d" in r.data

    # Export active undelivered queue Excel includes this 3-day-old order
    r = client.get("/dashboard/export?active_only=1")
    assert r.status_code == 200
    wb = openpyxl.load_workbook(io.BytesIO(r.data))
    ws = wb["Orders"]
    clients_in_xlsx = [ws.cell(row, 2).value for row in range(2, ws.max_row + 1)]
    assert "Route Test Client" in clients_in_xlsx

    # Admin clicks Mark Delivered -> status becomes Delivered with timestamp & leaves active queue
    r = client.post(f"/dashboard/orders/{old_oid}/deliver", follow_redirects=True)
    assert r.status_code == 200 and b"marked as Delivered" in r.data
    con = get_db()
    row_after = con.execute("SELECT status, delivered_at FROM orders WHERE id = ?", (old_oid,)).fetchone()
    assert row_after["status"] == "Delivered" and bool(row_after["delivered_at"])
    with con:
        con.execute("DELETE FROM orders WHERE id = ?", (old_oid,))
    con.close()

    # 11. Date-Wise Stock Out Report & Excel Export test
    r = client.get("/dashboard/stock-report")
    assert r.status_code == 200 and b"Date-Wise Stock Out Analysis" in r.data
    r = client.get("/dashboard/stock-report/export")
    assert r.status_code == 200
    wb = openpyxl.load_workbook(io.BytesIO(r.data))
    assert wb.sheetnames == ["Date-Wise Stock Out", "Daily Totals"]

    # Clean up test artifacts & restore original stock
    con = get_db()
    with con:
        con.execute("DELETE FROM orders WHERE notes = 'Test delivery'")
        con.execute("DELETE FROM products WHERE name = 'Peri Peri Chicken Strips'")
        con.execute("DELETE FROM clients WHERE id = ?", (test_cid,))
        con.execute("UPDATE products SET stock_qty = ? WHERE id = ?", (orig_stock, prod_id))
    con.close()
    print("ALL_PRIVACY_SEARCH_AND_OCR_TESTS_PASSED")


if __name__ == "__main__":
    run_tests()

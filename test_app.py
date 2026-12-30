"""End-to-end verification tests for Cognit OrderFlow (client login, password change, stock privacy, OCR, reports)."""
import io
import json
from datetime import datetime, timedelta
import openpyxl
import pymupdf
from PIL import Image, ImageDraw
from app import app
from db import IST, get_db, now_ist, scheduled_order_date


def _make_scanned_pdf() -> bytes:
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
    # Ensure clean slate if a prior test run aborted
    con = get_db()
    with con:
        con.execute("DELETE FROM clients WHERE name = ?", ("__TestClient__",))
        con.execute("DELETE FROM orders WHERE client_name = ?", ("Guest Hotel Test",))
    con.close()

    admin = app.test_client()
    shop = app.test_client()

    # 1. Ping & Admin login as Sunetra Exim
    assert admin.get("/ping").status_code == 200
    assert admin.get("/").status_code == 200
    r = admin.post(
        "/login",
        data={"email": "admin@sunetraexim.com", "password": "sunetra123"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Sunetra Exim" in r.data

    # 2. Client opens /shop/sunetra-exim directly (no login wall!) & can browse catalog immediately
    r = shop.get("/shop/sunetra-exim")
    assert r.status_code == 200 and b"Review Order" in r.data and b"Available" in r.data
    r = shop.get("/o/sunetra-exim/anything")
    assert r.status_code == 302 and "/shop/sunetra-exim" in r.headers["Location"]

    # 3. Admin creates a client account with username & password
    r = admin.post(
        "/dashboard/clients",
        data={
            "action": "add",
            "name": "__TestClient__",
            "phone": "919999999999",
            "username": "testclient",
            "password": "temp1234",
        },
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"temp1234" in r.data and b"testclient" in r.data

    con = get_db()
    prod = con.execute(
        "SELECT id, name, stock_qty FROM products WHERE business_id = 1 AND active = 1 LIMIT 1"
    ).fetchone()
    prod_id, prod_name, orig_stock = prod["id"], prod["name"], prod["stock_qty"]
    test_cid = con.execute("SELECT id FROM clients WHERE username = 'testclient'").fetchone()["id"]
    con.close()

    # 4. Admin updates stock to 20
    r = admin.post(
        "/dashboard/products",
        data={"action": "save_stock", f"stock_{prod_id}": "20"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Saved changes" in r.data

    # 4b. Instant guest checkout (client enters Name & Phone at final step without logging in)
    r = shop.post(
        "/shop/sunetra-exim",
        data={
            "client_name": "Guest Hotel Test",
            "client_phone": "919840999888",
            f"qty_{prod_id}": "3",
            f"unit_{prod_id}": "box",
            "notes": "Guest delivery",
        },
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Order #" in r.data and b"Received!" in r.data
    con = get_db()
    assert con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"] == 17
    with con:
        con.execute("DELETE FROM orders WHERE client_name = 'Guest Hotel Test'")
        con.execute("UPDATE products SET stock_qty = 20 WHERE id = ?", (prod_id,))
    con.close()

    # 5. Client signs in with wrong password -> blocked; right password -> portal
    r = shop.post("/shop/sunetra-exim/login", data={"username": "testclient", "password": "wrong"}, follow_redirects=True)
    assert b"Invalid username or password" in r.data
    r = shop.post("/shop/sunetra-exim/login", data={"username": "testclient", "password": "temp1234"}, follow_redirects=True)
    assert r.status_code == 200 and b"__TestClient__" in r.data and b"Available" in r.data
    assert b"Available: 20" not in r.data

    # 6. Ordering even when quantity exceeds warehouse stock is ALLOWED (admin informs client manually)
    assert b"Out of Stock" not in r.data
    r = shop.post(
        "/shop/sunetra-exim",
        data={f"qty_{prod_id}": "25", f"unit_{prod_id}": "box", "notes": "Large order"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Order #" in r.data
    con = get_db()
    assert con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"] == 0
    with con:
        con.execute("DELETE FROM orders WHERE notes = 'Large order'")
        con.execute("UPDATE products SET stock_qty = 20 WHERE id = ?", (prod_id,))
    con.close()

    # 7. Ordering 7 box succeeds & deducts stock to 13
    r = shop.post(
        "/shop/sunetra-exim",
        data={f"qty_{prod_id}": "7", f"unit_{prod_id}": "box", "notes": "Test delivery"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Order #" in r.data and b"7 box" in r.data
    con = get_db()
    assert con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"] == 13
    order_id = con.execute("SELECT id FROM orders WHERE notes = 'Test delivery' ORDER BY id DESC LIMIT 1").fetchone()["id"]
    con.close()

    # 8. Client cancels pending order -> stock restores to 20
    r = shop.post(f"/shop/sunetra-exim/cancel/{order_id}", follow_redirects=True)
    assert r.status_code == 200 and b"was cancelled" in r.data
    con = get_db()
    assert con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"] == 20
    con.close()

    # 9. Client self-service password change
    r = shop.post(
        "/shop/sunetra-exim/password",
        data={"current_password": "temp1234", "new_password": "mynewpassword", "confirm_password": "mynewpassword"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"password has been updated" in r.data
    shop.post("/shop/sunetra-exim/logout")
    r = shop.post("/shop/sunetra-exim/login", data={"username": "testclient", "password": "temp1234"}, follow_redirects=True)
    assert b"Invalid username or password" in r.data
    r = shop.post("/shop/sunetra-exim/login", data={"username": "testclient", "password": "mynewpassword"}, follow_redirects=True)
    assert b"__TestClient__" in r.data

    # 10. Admin shared shop QR & password reset
    qr_resp = admin.get("/dashboard/shop-qr")
    assert qr_resp.status_code == 200 and qr_resp.mimetype == "image/png" and len(qr_resp.data) > 200
    r = admin.post("/dashboard/clients", data={"action": "reset_password", "client_id": test_cid}, follow_redirects=True)
    assert r.status_code == 200 and b"Password reset" in r.data

    # 11. Excel & Scanned PDF OCR stock import
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Product Name", "Quantity", "Unit"])
    ws.append([prod_name, 15, "kg"])
    ws.append(["Peri Peri Chicken Strips", 30, "packs"])
    ebuf = io.BytesIO()
    wb.save(ebuf)
    r = admin.post(
        "/dashboard/products",
        data={"action": "parse_stock_file", "stock_file": (io.BytesIO(ebuf.getvalue()), "morning_stock.xlsx")},
        content_type="multipart/form-data",
    )
    assert r.status_code == 200 and b"Existing Match" in r.data and b"New Product" in r.data

    r = admin.post(
        "/dashboard/products",
        data={"action": "parse_stock_file", "stock_file": (io.BytesIO(_make_scanned_pdf()), "scanned.pdf")},
        content_type="multipart/form-data",
    )
    assert r.status_code == 200 and b"OCR Applied" in r.data

    # 12. Night-order carry-forward & Date-Wise Stock Report
    assert scheduled_order_date(18, datetime(2026, 12, 24, 21, 30, tzinfo=IST)) == ("2026-12-25", True)
    assert scheduled_order_date(18, datetime(2026, 12, 24, 10, 0, tzinfo=IST)) == ("2026-12-24", False)
    assert admin.get("/dashboard/stock-report").status_code == 200
    assert admin.get("/dashboard/stock-report/export").status_code == 200

    # Clean up test data
    con = get_db()
    with con:
        con.execute("DELETE FROM orders WHERE notes = 'Test delivery'")
        con.execute("DELETE FROM clients WHERE id = ?", (test_cid,))
        con.execute("UPDATE products SET stock_qty = ? WHERE id = ?", (orig_stock, prod_id))
    con.close()
    print("ALL_CLIENT_AUTH_AND_SAAS_TESTS_PASSED")


if __name__ == "__main__":
    run_tests()

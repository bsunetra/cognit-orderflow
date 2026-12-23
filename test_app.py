"""End-to-end verification tests for Cognit OrderFlow (including live stock tracking)."""
import io
import openpyxl
from app import app
from db import get_db


def run_tests():
    client = app.test_client()

    # 1. Landing & Login as Sunetra Exim
    assert client.get("/").status_code == 200
    r = client.post(
        "/login",
        data={"email": "admin@sunetraexim.com", "password": "sunetra123"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Sunetra Exim" in r.data

    # 2. Admin updates stock for Supreme Chicken Nuggets to 20
    con = get_db()
    prod = con.execute(
        "SELECT id, stock_qty FROM products WHERE name = ?", ("Supreme Chicken Nuggets",)
    ).fetchone()
    prod_id = prod["id"]
    orig_stock = prod["stock_qty"]
    con.close()

    r = client.post(
        "/dashboard/products",
        data={"action": "save_stock", f"stock_{prod_id}": "20"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Updated stock levels" in r.data

    # 3. Client portal displays Available: 20
    r = client.get("/o/sunetra-exim/marina-demo")
    assert r.status_code == 200 and b"Available: 20" in r.data

    # 4. Ordering more than available stock is blocked
    r = client.post(
        "/o/sunetra-exim/marina-demo",
        data={f"qty_{prod_id}": "25", f"unit_{prod_id}": "box", "notes": "Too big"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Insufficient stock" in r.data

    # 5. Ordering 7 box succeeds & deducts stock to 13
    r = client.post(
        "/o/sunetra-exim/marina-demo",
        data={f"qty_{prod_id}": "7", f"unit_{prod_id}": "box", "notes": "Test delivery"},
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Order #" in r.data and b"7 box" in r.data

    con = get_db()
    after_order_stock = con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"]
    order_id = con.execute("SELECT id FROM orders WHERE notes = 'Test delivery' ORDER BY id DESC LIMIT 1").fetchone()["id"]
    con.close()
    assert after_order_stock == 13, f"Expected stock 13, got {after_order_stock}"

    # 6. Excel Export verification
    r = client.get("/dashboard/export")
    assert r.status_code == 200
    wb = openpyxl.load_workbook(io.BytesIO(r.data))
    assert wb.sheetnames == ["Orders", "Pick List"]
    ws = wb["Orders"]
    assert [c.value for c in ws[1]] == ["Date", "Client Name", "Product Name", "Quantity"]
    qty_values = [ws.cell(row, 4).value for row in range(2, ws.max_row + 1)]
    assert "7 box" in qty_values
    pl = wb["Pick List"]
    assert [c.value for c in pl[1]] == ["Product Name", "Unit", "Total Quantity (Active Orders)"]

    # 7. Client cancels pending order -> stock restores back to 20
    r = client.post(f"/o/sunetra-exim/marina-demo/cancel/{order_id}", follow_redirects=True)
    assert r.status_code == 200 and b"was cancelled" in r.data
    con = get_db()
    restored_stock = con.execute("SELECT stock_qty FROM products WHERE id = ?", (prod_id,)).fetchone()["stock_qty"]
    assert restored_stock == 20, f"Expected restored stock 20, got {restored_stock}"

    # 8. Multi-tenant isolation test
    c2 = app.test_client()
    r = c2.post(
        "/register",
        data={
            "name": "Apex Dairy Foods",
            "email": "owner@apexdairy.test",
            "password": "password123",
            "default_unit": "kg",
        },
        follow_redirects=True,
    )
    assert r.status_code == 200 and b"Apex Dairy Foods" in r.data
    assert b"Hotel Marina Grand" not in c2.get("/dashboard").data

    # Clean up test artifacts & restore original stock
    with con:
        con.execute("DELETE FROM businesses WHERE email = ?", ("owner@apexdairy.test",))
        con.execute("DELETE FROM orders WHERE notes = ?", ("Test delivery",))
        con.execute("UPDATE products SET stock_qty = ? WHERE id = ?", (orig_stock, prod_id))
    con.close()
    print("ALL_STOCK_AND_SAAS_TESTS_PASSED")


if __name__ == "__main__":
    run_tests()

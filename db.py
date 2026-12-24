"""Multi-tenant SQLite database layer for Cognit OrderFlow (by Cognit AI)."""
import os
import re
import secrets
import sqlite3
from datetime import datetime, timedelta, timezone
from werkzeug.security import generate_password_hash

IST = timezone(timedelta(hours=5, minutes=30))
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.environ.get("DATABASE_PATH", os.path.join(DATA_DIR, "orderflow.db"))

SUNETRA_VEG = ["Potato Kievs", "Cheese Corn Bites", "Veggie Kievs"]
SUNETRA_NONVEG = [
    "Supreme Chicken Nuggets",
    "Chicken Mini Kievs",
    "Chicken Breaded Lollipop",
    "Spicy Chicken Popcorn",
    "Crispy Chicken Popcorn",
    "Spicy Chicken Snacker",
    "Chicken Burger Patty",
    "Crispy Chicken Patty",
    "Chicken Burger Patty (NC)",
    "Chicken Chilli Cheese Burger Patty",
    "Hot Crispy Chicken Wings",
    "Spicy Chicken Fingers",
    "Chicken Drummers",
    "Breakfast Chicken Sausage",
    "Chicken Cocktail Sausage",
    "Popular Chicken Sausage",
    "Chicken Frankfurter",
    "Chicken Ham",
    "Chicken Salami Sliced",
    "Smoked Chicken Breast",
    "Chicken Bacon",
    "Chicken Chilli Cheese Coin",
    "Chicken Meat Ball",
    "Chicken Kebab E Seekh",
    "Chicken Tikka",
    "Crispy Chicken Tenders",
    "Spicy Chicken Drumstick",
    "Chicken Breaded Roll",
]


def now_ist():
    return datetime.now(IST)


def today_iso():
    return now_ist().strftime("%Y-%m-%d")


def scheduled_order_date(cutoff_hour: int | None = 18, ref_dt: datetime | None = None) -> tuple[str, bool]:
    """Return (YYYY-MM-DD, carried_to_next_day).
    If current IST hour >= cutoff_hour (e.g. 18 = 6 PM), carry forward to tomorrow.
    Pass cutoff_hour=24 or None to disable carry-forward.
    """
    dt = ref_dt or now_ist()
    if cutoff_hour is not None and 0 <= cutoff_hour < 24 and dt.hour >= cutoff_hour:
        return (dt + timedelta(days=1)).strftime("%Y-%m-%d"), True
    return dt.strftime("%Y-%m-%d"), False


def format_date_dmy(iso_date: str) -> str:
    try:
        return datetime.strptime(iso_date, "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return iso_date


def slugify(text: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")
    return s or "business"


def get_db() -> sqlite3.Connection:
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    return con


def init_db():
    con = get_db()
    with con:
        con.executescript(
            """
            CREATE TABLE IF NOT EXISTS businesses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                slug TEXT UNIQUE NOT NULL,
                email TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                whatsapp_number TEXT DEFAULT '',
                default_unit TEXT DEFAULT '1 kg pack',
                accent_color TEXT DEFAULT '#0f766e',
                order_cutoff_hour INTEGER DEFAULT 18,
                plan TEXT DEFAULT 'Pilot',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                business_id INTEGER NOT NULL REFERENCES businesses(id) ON DELETE CASCADE,
                name TEXT NOT NULL,
                category TEXT DEFAULT 'General',
                unit TEXT DEFAULT 'kg',
                stock_qty REAL DEFAULT 50,
                track_stock INTEGER DEFAULT 1,
                active INTEGER DEFAULT 1,
                sort_order INTEGER DEFAULT 0,
                UNIQUE(business_id, name)
            );

            CREATE TABLE IF NOT EXISTS clients (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                business_id INTEGER NOT NULL REFERENCES businesses(id) ON DELETE CASCADE,
                name TEXT NOT NULL,
                phone TEXT DEFAULT '',
                token TEXT UNIQUE NOT NULL,
                notes TEXT DEFAULT '',
                active INTEGER DEFAULT 1,
                created_at TEXT NOT NULL,
                UNIQUE(business_id, name)
            );

            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                business_id INTEGER NOT NULL REFERENCES businesses(id) ON DELETE CASCADE,
                client_id INTEGER REFERENCES clients(id) ON DELETE SET NULL,
                client_name TEXT NOT NULL,
                order_date TEXT NOT NULL,
                status TEXT DEFAULT 'Pending',
                source TEXT DEFAULT 'Portal',
                notes TEXT DEFAULT '',
                carried_forward INTEGER DEFAULT 0,
                delivered_at TEXT DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS order_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_id INTEGER NOT NULL REFERENCES orders(id) ON DELETE CASCADE,
                product_id INTEGER REFERENCES products(id) ON DELETE SET NULL,
                product_name TEXT NOT NULL,
                quantity_num REAL,
                quantity_text TEXT NOT NULL,
                review_note TEXT DEFAULT ''
            );

            CREATE INDEX IF NOT EXISTS idx_products_biz ON products(business_id);
            CREATE INDEX IF NOT EXISTS idx_clients_biz ON clients(business_id);
            CREATE INDEX IF NOT EXISTS idx_orders_biz_date ON orders(business_id, order_date);
            CREATE INDEX IF NOT EXISTS idx_order_items_order ON order_items(order_id);
            """
        )
        # Safe schema migrations for existing databases
        p_cols = {r["name"] for r in con.execute("PRAGMA table_info(products)").fetchall()}
        if "stock_qty" not in p_cols:
            con.execute("ALTER TABLE products ADD COLUMN stock_qty REAL DEFAULT 50")
        if "track_stock" not in p_cols:
            con.execute("ALTER TABLE products ADD COLUMN track_stock INTEGER DEFAULT 1")

        b_cols = {r["name"] for r in con.execute("PRAGMA table_info(businesses)").fetchall()}
        if "order_cutoff_hour" not in b_cols:
            con.execute("ALTER TABLE businesses ADD COLUMN order_cutoff_hour INTEGER DEFAULT 18")

        o_cols = {r["name"] for r in con.execute("PRAGMA table_info(orders)").fetchall()}
        if "carried_forward" not in o_cols:
            con.execute("ALTER TABLE orders ADD COLUMN carried_forward INTEGER DEFAULT 0")
        if "delivered_at" not in o_cols:
            con.execute("ALTER TABLE orders ADD COLUMN delivered_at TEXT DEFAULT ''")
        # Normalize legacy 'Dispatched' status to 'Delivered'
        con.execute("UPDATE orders SET status = 'Delivered' WHERE status = 'Dispatched'")
    seed_sunetra_exim(con)
    con.close()


def restore_order_stock(con: sqlite3.Connection, order_id: int):
    """Add back stock for all tracked items in an order (used on cancel/delete/edit)."""
    items = con.execute(
        "SELECT product_id, quantity_num FROM order_items WHERE order_id = ?",
        (order_id,),
    ).fetchall()
    for it in items:
        if it["product_id"] and it["quantity_num"]:
            con.execute(
                "UPDATE products SET stock_qty = stock_qty + ? WHERE id = ? AND track_stock = 1",
                (float(it["quantity_num"]), it["product_id"]),
            )


def deduct_order_stock(con: sqlite3.Connection, order_id: int):
    """Deduct stock for all tracked items in an order (clamped at 0)."""
    items = con.execute(
        "SELECT product_id, quantity_num FROM order_items WHERE order_id = ?",
        (order_id,),
    ).fetchall()
    for it in items:
        if it["product_id"] and it["quantity_num"]:
            con.execute(
                "UPDATE products SET stock_qty = MAX(0, stock_qty - ?) WHERE id = ? AND track_stock = 1",
                (float(it["quantity_num"]), it["product_id"]),
            )


def seed_sunetra_exim(con: sqlite3.Connection):
    existing = con.execute(
        "SELECT id FROM businesses WHERE email = ?", ("admin@sunetraexim.com",)
    ).fetchone()
    if existing:
        return

    ts = now_ist().isoformat(timespec="seconds")
    with con:
        cur = con.execute(
            """
            INSERT INTO businesses (name, slug, email, password_hash, whatsapp_number, default_unit, accent_color, plan, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                "Sunetra Exim",
                "sunetra-exim",
                "admin@sunetraexim.com",
                generate_password_hash("sunetra123"),
                "919840000000",
                "1 kg pack",
                "#0f766e",
                "Pilot",
                ts,
            ),
        )
        biz_id = cur.lastrowid

        products = [
            (biz_id, name, "Non-Veg", "kg", 40 if i % 7 != 0 else 5, 1, 1, i)
            for i, name in enumerate(SUNETRA_NONVEG)
        ]
        products += [
            (biz_id, name, "Veg", "kg", 30 if i != 2 else 0, 1, 1, len(SUNETRA_NONVEG) + i)
            for i, name in enumerate(SUNETRA_VEG)
        ]
        con.executemany(
            "INSERT INTO products (business_id, name, category, unit, stock_qty, track_stock, active, sort_order) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            products,
        )

        sample_clients = [
            ("Hotel Marina Grand", "919840111222", "marina-demo", "Morning delivery before 8 AM"),
            ("FreshMart Cold Storage", "919840333444", "freshmart-demo", "Bulk weekly orders"),
            ("Bayview Grill & Cafe", "919840555666", "bayview-demo", "Prefers nuggets & wings"),
        ]
        client_ids = {}
        for name, phone, token, notes in sample_clients:
            c = con.execute(
                """
                INSERT INTO clients (business_id, name, phone, token, notes, active, created_at)
                VALUES (?, ?, ?, ?, ?, 1, ?)
                """,
                (biz_id, name, phone, token, notes, ts),
            )
            client_ids[name] = c.lastrowid

        prod_map = {
            r["name"]: r["id"]
            for r in con.execute("SELECT id, name FROM products WHERE business_id = ?", (biz_id,)).fetchall()
        }

        today = today_iso()
        # Sample order 1
        o1 = con.execute(
            """
            INSERT INTO orders (business_id, client_id, client_name, order_date, status, source, notes, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (biz_id, client_ids["Hotel Marina Grand"], "Hotel Marina Grand", today, "Confirmed", "Portal", "Deliver before 8 AM", ts),
        ).lastrowid
        con.executemany(
            "INSERT INTO order_items (order_id, product_id, product_name, quantity_num, quantity_text, review_note) VALUES (?, ?, ?, ?, ?, ?)",
            [
                (o1, prod_map["Supreme Chicken Nuggets"], "Supreme Chicken Nuggets", 10, "10", ""),
                (o1, prod_map["Hot Crispy Chicken Wings"], "Hot Crispy Chicken Wings", 6, "6", ""),
                (o1, prod_map["Cheese Corn Bites"], "Cheese Corn Bites", 4, "4", ""),
            ],
        )

        # Sample order 2
        o2 = con.execute(
            """
            INSERT INTO orders (business_id, client_id, client_name, order_date, status, source, notes, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (biz_id, client_ids["Bayview Grill & Cafe"], "Bayview Grill & Cafe", today, "Pending", "Portal", "", ts),
        ).lastrowid
        con.executemany(
            "INSERT INTO order_items (order_id, product_id, product_name, quantity_num, quantity_text, review_note) VALUES (?, ?, ?, ?, ?, ?)",
            [
                (o2, prod_map["Spicy Chicken Popcorn"], "Spicy Chicken Popcorn", 5, "5", ""),
                (o2, prod_map["Chicken Burger Patty"], "Chicken Burger Patty", 8, "8", ""),
            ],
        )


def generate_client_token() -> str:
    return secrets.token_urlsafe(8)

"""Multi-tenant database layer for Cognit OrderFlow (by Cognit AI).
Supports SQLite locally and PostgreSQL (Neon / Supabase / Render) in production via DATABASE_URL.
"""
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

FRUITIFY_PRODUCTS = [
    # Cold Coffee
    ("Fruitify Cold Coffee - Classic", "Fruitify - Cold Coffee", "/static/images/fruitify/fruitify-cold-coffee-classic.jpg"),
    ("Fruitify Cold Coffee - French Vanilla", "Fruitify - Cold Coffee", "/static/images/fruitify/fruitify-cold-coffee-french-vanilla.jpg"),
    ("Fruitify Cold Coffee - Hazelnut", "Fruitify - Cold Coffee", "/static/images/fruitify/fruitify-cold-coffee-hazelnut.jpg"),
    ("Fruitify Cold Coffee - Belgium Chocolate", "Fruitify - Cold Coffee", "/static/images/fruitify/fruitify-cold-coffee-belgium-chocolate.jpg"),
    # Daily Delights
    ("Fruitify Juice - Watermelon", "Fruitify - Daily Delights", "/static/images/fruitify/fruitify-juice-watermelon.jpg"),
    ("Fruitify Juice - Muskmelon", "Fruitify - Daily Delights", "/static/images/fruitify/fruitify-juice-muskmelon.jpg"),
    ("Fruitify Juice - Pineapple", "Fruitify - Daily Delights", "/static/images/fruitify/fruitify-juice-pineapple.jpg"),
    ("Fruitify Juice - Papaya", "Fruitify - Daily Delights", "/static/images/fruitify/fruitify-juice-papaya.jpg"),
    ("Fruitify Juice - Guava", "Fruitify - Daily Delights", "/static/images/fruitify/fruitify-juice-guava.jpg"),
    # Exotic
    ("Fruitify Exotic - Mango", "Fruitify - Exotic", "/static/images/fruitify/fruitify-exotic-mango.jpg"),
    ("Fruitify Exotic - Chikoo", "Fruitify - Exotic", "/static/images/fruitify/fruitify-exotic-chikoo.jpg"),
    ("Fruitify Exotic - Custard Apple / Sitaphal", "Fruitify - Exotic", "/static/images/fruitify/fruitify-exotic-custard-apple-sitaphal.jpg"),
    ("Fruitify Exotic - Jackfruit", "Fruitify - Exotic", "/static/images/fruitify/fruitify-exotic-jackfruit.jpg"),
    ("Fruitify Exotic - Jamun", "Fruitify - Exotic", "/static/images/fruitify/fruitify-exotic-jamun.jpg"),
    ("Fruitify Exotic - Strawberry", "Fruitify - Exotic", "/static/images/fruitify/fruitify-exotic-strawberry.jpg"),
    # Milkshake
    ("Fruitify Milkshake - Mango", "Fruitify - Milkshake", "/static/images/fruitify/fruitify-milkshake-mango.jpg"),
    ("Fruitify Milkshake - Chikoo", "Fruitify - Milkshake", "/static/images/fruitify/fruitify-milkshake-chikoo.jpg"),
    ("Fruitify Milkshake - Custard Apple / Sitaphal", "Fruitify - Milkshake", "/static/images/fruitify/fruitify-milkshake-custard-apple-sitaphal.jpg"),
    ("Fruitify Milkshake - Jackfruit", "Fruitify - Milkshake", "/static/images/fruitify/fruitify-milkshake-jackfruit.jpg"),
    ("Fruitify Milkshake - Strawberry", "Fruitify - Milkshake", "/static/images/fruitify/fruitify-milkshake-strawberry.jpg"),
]


def _database_url() -> str:
    url = os.environ.get("DATABASE_URL", "").strip()
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://") :]
    return url


def is_postgres() -> bool:
    return _database_url().startswith("postgresql://")


class DualRow(dict):
    """Dict row that also supports integer indexing like sqlite3.Row."""

    def __init__(self, columns, values):
        super().__init__(zip(columns, values))
        self._values = tuple(values)

    def __getitem__(self, key):
        if isinstance(key, int):
            return self._values[key]
        return super().__getitem__(key)


class PgCursorWrapper:
    def __init__(self, cur, lastrowid=None):
        self._cur = cur
        self.lastrowid = lastrowid
        self.rowcount = cur.rowcount

    def _wrap(self, row):
        if row is None:
            return None
        cols = [d.name for d in self._cur.description]
        return DualRow(cols, row)

    def fetchone(self):
        return self._wrap(self._cur.fetchone())

    def fetchall(self):
        if not self._cur.description:
            return []
        cols = [d.name for d in self._cur.description]
        return [DualRow(cols, r) for r in self._cur.fetchall()]


class PgConnectionWrapper:
    """Thin wrapper around psycopg connection to match sqlite3's interface (?, context manager, lastrowid)."""

    def __init__(self, conn, pool=None):
        self._conn = conn
        self._pool = pool
        self._closed = False

    def _translate(self, sql: str) -> str:
        return sql.replace("?", "%s")

    def _reconnect(self):
        import psycopg

        try:
            if self._pool is not None:
                self._conn.close()
                self._pool.putconn(self._conn)
                self._conn = self._pool.getconn(timeout=10)
            else:
                self._conn.close()
                self._conn = psycopg.connect(_database_url())
        except Exception:
            self._pool = None
            self._conn = psycopg.connect(_database_url())

    def execute(self, sql: str, params=()):
        import psycopg

        q = self._translate(sql).strip()
        want_id = (
            q.upper().startswith("INSERT INTO")
            and "RETURNING" not in q.upper()
            and "ON CONFLICT" not in q.upper()
        )
        for attempt in range(2):
            try:
                cur = self._conn.cursor()
                if want_id:
                    cur.execute(q.rstrip(";") + " RETURNING id", params)
                    row = cur.fetchone()
                    return PgCursorWrapper(cur, lastrowid=row[0] if row else None)
                cur.execute(q, params)
                return PgCursorWrapper(cur)
            except (psycopg.OperationalError, psycopg.InterfaceError):
                if attempt == 0:
                    self._reconnect()
                    continue
                raise

    def executemany(self, sql: str, seq_of_params):
        q = self._translate(sql)
        cur = self._conn.cursor()
        cur.executemany(q, seq_of_params)
        return PgCursorWrapper(cur)

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        if self._closed:
            return
        self._closed = True
        if self._pool is not None:
            try:
                self._conn.rollback()
            except Exception:
                pass
            self._pool.putconn(self._conn)
        else:
            self._conn.close()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if exc_type is None:
            self._conn.commit()
        else:
            self._conn.rollback()
        return False


_pg_pool = None
_pg_pool_pid = None


def _get_pg_pool():
    global _pg_pool, _pg_pool_pid
    pid = os.getpid()
    if _pg_pool is None or _pg_pool_pid != pid:
        from psycopg_pool import ConnectionPool

        _pg_pool = ConnectionPool(
            conninfo=_database_url(),
            min_size=1,
            max_size=10,
            max_idle=60,
            max_lifetime=300,
            open=True,
        )
        _pg_pool_pid = pid
    return _pg_pool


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


def get_db():
    if is_postgres():
        try:
            pool = _get_pg_pool()
            conn = pool.getconn(timeout=10)
            if conn.closed:
                pool.putconn(conn)
                import psycopg

                return PgConnectionWrapper(psycopg.connect(_database_url()))
            return PgConnectionWrapper(conn, pool=pool)
        except Exception:
            import psycopg

            return PgConnectionWrapper(psycopg.connect(_database_url()))
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    return con


def init_db():
    con = get_db()
    pk = "SERIAL PRIMARY KEY" if is_postgres() else "INTEGER PRIMARY KEY AUTOINCREMENT"
    real_type = "DOUBLE PRECISION" if is_postgres() else "REAL"

    stmts = [
        f"""
        CREATE TABLE IF NOT EXISTS businesses (
            id {pk},
            name TEXT NOT NULL,
            slug TEXT UNIQUE NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            whatsapp_number TEXT DEFAULT '',
            default_unit TEXT DEFAULT 'kg',
            accent_color TEXT DEFAULT '#0f766e',
            order_cutoff_hour INTEGER DEFAULT 18,
            plan TEXT DEFAULT 'Pilot',
            created_at TEXT NOT NULL
        )
        """,
        f"""
        CREATE TABLE IF NOT EXISTS products (
            id {pk},
            business_id INTEGER NOT NULL REFERENCES businesses(id) ON DELETE CASCADE,
            name TEXT NOT NULL,
            category TEXT DEFAULT 'General',
            unit TEXT DEFAULT 'kg',
            stock_qty {real_type} DEFAULT 50,
            track_stock INTEGER DEFAULT 1,
            image_url TEXT DEFAULT '',
            active INTEGER DEFAULT 1,
            sort_order INTEGER DEFAULT 0,
            UNIQUE(business_id, name)
        )
        """,
        f"""
        CREATE TABLE IF NOT EXISTS clients (
            id {pk},
            business_id INTEGER NOT NULL REFERENCES businesses(id) ON DELETE CASCADE,
            name TEXT NOT NULL,
            username TEXT DEFAULT '',
            password_hash TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            token TEXT UNIQUE NOT NULL,
            notes TEXT DEFAULT '',
            active INTEGER DEFAULT 1,
            created_at TEXT NOT NULL,
            UNIQUE(business_id, name)
        )
        """,
        f"""
        CREATE TABLE IF NOT EXISTS orders (
            id {pk},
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
        )
        """,
        f"""
        CREATE TABLE IF NOT EXISTS order_items (
            id {pk},
            order_id INTEGER NOT NULL REFERENCES orders(id) ON DELETE CASCADE,
            product_id INTEGER REFERENCES products(id) ON DELETE SET NULL,
            product_name TEXT NOT NULL,
            quantity_num {real_type},
            quantity_text TEXT NOT NULL,
            review_note TEXT DEFAULT ''
        )
        """,
    ]

    index_stmts = [
        "CREATE INDEX IF NOT EXISTS idx_products_biz ON products(business_id)",
        "CREATE INDEX IF NOT EXISTS idx_clients_biz ON clients(business_id)",
        "CREATE INDEX IF NOT EXISTS idx_clients_biz_user ON clients(business_id, username)",
        "CREATE INDEX IF NOT EXISTS idx_orders_biz_date ON orders(business_id, order_date)",
        "CREATE INDEX IF NOT EXISTS idx_orders_biz_status ON orders(business_id, status)",
        "CREATE INDEX IF NOT EXISTS idx_order_items_order ON order_items(order_id)",
    ]

    with con:
        for s in stmts:
            con.execute(s)

        if not is_postgres():
            p_cols = {r["name"] for r in con.execute("PRAGMA table_info(products)").fetchall()}
            if "stock_qty" not in p_cols:
                con.execute("ALTER TABLE products ADD COLUMN stock_qty REAL DEFAULT 50")
            if "track_stock" not in p_cols:
                con.execute("ALTER TABLE products ADD COLUMN track_stock INTEGER DEFAULT 1")
            if "image_url" not in p_cols:
                con.execute("ALTER TABLE products ADD COLUMN image_url TEXT DEFAULT ''")

            b_cols = {r["name"] for r in con.execute("PRAGMA table_info(businesses)").fetchall()}
            if "order_cutoff_hour" not in b_cols:
                con.execute("ALTER TABLE businesses ADD COLUMN order_cutoff_hour INTEGER DEFAULT 18")

            o_cols = {r["name"] for r in con.execute("PRAGMA table_info(orders)").fetchall()}
            if "carried_forward" not in o_cols:
                con.execute("ALTER TABLE orders ADD COLUMN carried_forward INTEGER DEFAULT 0")
            if "delivered_at" not in o_cols:
                con.execute("ALTER TABLE orders ADD COLUMN delivered_at TEXT DEFAULT ''")

            c_cols = {r["name"] for r in con.execute("PRAGMA table_info(clients)").fetchall()}
            if "username" not in c_cols:
                con.execute("ALTER TABLE clients ADD COLUMN username TEXT DEFAULT ''")
            if "password_hash" not in c_cols:
                con.execute("ALTER TABLE clients ADD COLUMN password_hash TEXT DEFAULT ''")
        else:
            con.execute("ALTER TABLE products ADD COLUMN IF NOT EXISTS stock_qty DOUBLE PRECISION DEFAULT 50")
            con.execute("ALTER TABLE products ADD COLUMN IF NOT EXISTS track_stock INTEGER DEFAULT 1")
            con.execute("ALTER TABLE products ADD COLUMN IF NOT EXISTS image_url TEXT DEFAULT ''")
            con.execute("ALTER TABLE businesses ADD COLUMN IF NOT EXISTS order_cutoff_hour INTEGER DEFAULT 18")
            con.execute("ALTER TABLE orders ADD COLUMN IF NOT EXISTS carried_forward INTEGER DEFAULT 0")
            con.execute("ALTER TABLE orders ADD COLUMN IF NOT EXISTS delivered_at TEXT DEFAULT ''")
            con.execute("ALTER TABLE clients ADD COLUMN IF NOT EXISTS username TEXT DEFAULT ''")
            con.execute("ALTER TABLE clients ADD COLUMN IF NOT EXISTS password_hash TEXT DEFAULT ''")

        for idx_sql in index_stmts:
            con.execute(idx_sql)

        con.execute("UPDATE orders SET status = 'Delivered' WHERE status = 'Dispatched'")

    seed_sunetra_exim(con)
    con.close()


def restore_order_stock(con, order_id: int):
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


def deduct_order_stock(con, order_id: int):
    """Deduct stock for all tracked items in an order (clamped at 0, SQLite & PostgreSQL safe)."""
    items = con.execute(
        "SELECT product_id, quantity_num FROM order_items WHERE order_id = ?",
        (order_id,),
    ).fetchall()
    for it in items:
        if it["product_id"] and it["quantity_num"]:
            q = float(it["quantity_num"])
            con.execute(
                "UPDATE products SET stock_qty = CASE WHEN stock_qty - ? < 0 THEN 0 ELSE stock_qty - ? END WHERE id = ? AND track_stock = 1",
                (q, q, it["product_id"]),
            )


def seed_sunetra_exim(con):
    existing = con.execute(
        "SELECT id, default_unit FROM businesses WHERE email = ?", ("admin@sunetraexim.com",)
    ).fetchone()
    if existing:
        biz_id = existing["id"]
        biz_unit = existing["default_unit"] or "box"
        # Ensure all 20 Fruitify products are added to existing Sunetra Exim workspace without touching existing stock
        with con:
            for idx, (fname, fcat, fimg) in enumerate(FRUITIFY_PRODUCTS):
                con.execute(
                    """
                    INSERT INTO products (business_id, name, category, unit, stock_qty, track_stock, image_url, active, sort_order)
                    VALUES (?, ?, ?, ?, 0, 1, ?, 1, ?)
                    ON CONFLICT (business_id, name) DO NOTHING
                    """,
                    (biz_id, fname, fcat, biz_unit, fimg, 100 + idx),
                )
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
                "box",
                "#0f766e",
                "Pilot",
                ts,
            ),
        )
        biz_id = cur.lastrowid

        products = [
            (biz_id, name, "Non-Veg", "box", 40 if i % 7 != 0 else 5, 1, "", 1, i)
            for i, name in enumerate(SUNETRA_NONVEG)
        ]
        products += [
            (biz_id, name, "Veg", "box", 30 if i != 2 else 0, 1, "", 1, len(SUNETRA_NONVEG) + i)
            for i, name in enumerate(SUNETRA_VEG)
        ]
        products += [
            (biz_id, fname, fcat, "box", 20, 1, fimg, 1, 100 + idx)
            for idx, (fname, fcat, fimg) in enumerate(FRUITIFY_PRODUCTS)
        ]
        con.executemany(
            "INSERT INTO products (business_id, name, category, unit, stock_qty, track_stock, image_url, active, sort_order) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            products,
        )


def generate_client_token() -> str:
    return secrets.token_urlsafe(8)


def generate_temp_password() -> str:
    alphabet = "abcdefghjkmnpqrstuvwxyz23456789"
    return "".join(secrets.choice(alphabet) for _ in range(8))

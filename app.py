"""Cognit OrderFlow — Multi-Tenant B2B Ordering SaaS by Cognit AI."""
import base64
import functools
import io
import json
import os
import time
import urllib.parse
from datetime import date, timedelta
import segno
from PIL import Image
from flask import (
    Flask,
    abort,
    flash,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash

from db import (
    deduct_order_stock,
    format_date_dmy,
    generate_client_token,
    generate_temp_password,
    get_db,
    init_db,
    now_ist,
    restore_order_stock,
    scheduled_order_date,
    slugify,
    today_iso,
)
from excel_export import build_orders_workbook, build_stock_report_workbook
from stock_importer import extract_stock_items
from whatsapp_parser import parse_whatsapp_text

app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)
app.secret_key = os.environ.get("SECRET_KEY", "cognit-orderflow-dev-secret-change-in-prod")
app.config["MAX_CONTENT_LENGTH"] = 4 * 1024 * 1024  # 4 MB max upload
app.config["SEND_FILE_MAX_AGE_DEFAULT"] = 86400     # Cache static assets for 24h
app.permanent_session_lifetime = timedelta(days=30)

init_db()

# Lightweight 60-second in-memory cache for business profiles (avoids 1 extra DB round-trip on every click)
_BIZ_CACHE: dict[int, tuple[float, dict]] = {}
_BIZ_CACHE_TTL = 60.0


def _invalidate_biz_cache(biz_id: int | None = None):
    if biz_id is None:
        _BIZ_CACHE.clear()
    else:
        _BIZ_CACHE.pop(biz_id, None)


@app.before_request
def load_logged_in_business():
    if request.endpoint == "static":
        return
    biz_id = session.get("business_id")
    g.business = None
    if biz_id:
        cached = _BIZ_CACHE.get(biz_id)
        now_t = time.monotonic()
        if cached and (now_t - cached[0]) < _BIZ_CACHE_TTL:
            g.business = cached[1]
            return
        con = get_db()
        row = con.execute("SELECT * FROM businesses WHERE id = ?", (biz_id,)).fetchone()
        con.close()
        if row:
            biz_dict = dict(row)
            _BIZ_CACHE[biz_id] = (now_t, biz_dict)
            g.business = biz_dict


def product_image_url(product) -> str:
    """Return custom product image if uploaded/set, else smart studio food photo based on product name/category."""
    custom = (product["image_url"] if "image_url" in product.keys() else "") or ""
    if custom.strip():
        return custom.strip()
    name = (product["name"] or "").lower()
    cat = (product["category"] or "").lower()
    if cat == "veg" or any(k in name for k in ("veg", "potato", "corn", "paneer", "cheese corn")):
        fname = "veg.jpg"
    elif "kiev" in name:
        fname = "kievs.jpg"
    elif any(k in name for k in ("wing", "lollipop", "drummer", "drumstick")):
        fname = "wings.jpg"
    elif any(k in name for k in ("patty", "burger", "coin")):
        fname = "patty.jpg"
    elif any(k in name for k in ("sausage", "frank", "salami", "ham", "bacon", "smoked", "breast")):
        fname = "sausage.jpg"
    elif any(k in name for k in ("kebab", "tikka", "meat ball", "meatball", "roll")):
        fname = "kebab.jpg"
    else:
        fname = "nuggets.jpg"
    return url_for("static", filename=f"images/{fname}")


@app.context_processor
def inject_helpers():
    return {
        "current_business": g.get("business"),
        "format_date_dmy": format_date_dmy,
        "today_iso": today_iso(),
        "product_image_url": product_image_url,
    }


def login_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if g.business is None:
            flash("Please sign in to access your workspace.", "warning")
            return redirect(url_for("login", next=request.path))
        return view(*args, **kwargs)

    return wrapped


# ---------------------------------------------------------------------------
# Public / Auth Routes
# ---------------------------------------------------------------------------

@app.route("/ping")
def ping():
    """Lightweight keep-alive endpoint for UptimeRobot / cron-job.org (prevents Render free-tier sleep)."""
    return "ok", 200


@app.route("/")
def index():
    if g.business:
        return redirect(url_for("dashboard"))
    return render_template("landing.html")


@app.route("/register", methods=["GET", "POST"])
def register():
    if g.business:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        whatsapp = request.form.get("whatsapp_number", "").strip()
        default_unit = request.form.get("default_unit", "1 kg pack").strip() or "1 kg pack"

        if not name or not email or len(password) < 6:
            flash("Business name, valid email, and a password of at least 6 characters are required.", "error")
            return render_template("auth.html", mode="register", form=request.form)

        con = get_db()
        if con.execute("SELECT 1 FROM businesses WHERE email = ?", (email,)).fetchone():
            con.close()
            flash("An account with this email already exists. Please sign in.", "error")
            return render_template("auth.html", mode="register", form=request.form)

        base_slug = slugify(name)
        slug = base_slug
        n = 2
        while con.execute("SELECT 1 FROM businesses WHERE slug = ?", (slug,)).fetchone():
            slug = f"{base_slug}-{n}"
            n += 1

        ts = now_ist().isoformat(timespec="seconds")
        with con:
            cur = con.execute(
                """
                INSERT INTO businesses (name, slug, email, password_hash, whatsapp_number, default_unit, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (name, slug, email, generate_password_hash(password), whatsapp, default_unit, ts),
            )
            biz_id = cur.lastrowid
        con.close()

        session.clear()
        session["business_id"] = biz_id
        flash(f"Welcome to Cognit OrderFlow! Your workspace for {name} is ready.", "success")
        return redirect(url_for("products"))

    return render_template("auth.html", mode="register", form={})


@app.route("/login", methods=["GET", "POST"])
def login():
    if g.business:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        con = get_db()
        biz = con.execute("SELECT * FROM businesses WHERE email = ?", (email,)).fetchone()
        con.close()
        if biz and check_password_hash(biz["password_hash"], password):
            session.clear()
            session["business_id"] = biz["id"]
            next_url = request.args.get("next") or url_for("dashboard")
            return redirect(next_url)
        flash("Invalid email or password.", "error")
        return render_template("auth.html", mode="login", form=request.form)

    return render_template("auth.html", mode="login", form={})


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    flash("Signed out successfully.", "info")
    return redirect(url_for("index"))


# ---------------------------------------------------------------------------
# Dashboard — Orders & Excel Export
# ---------------------------------------------------------------------------

def _fetch_filtered_orders(
    con, biz_id: int, date_from: str, date_to: str, status: str, client_id: str, active_only: bool = False
):
    sql = """
        SELECT o.id, o.client_id, o.client_name, o.order_date, o.status, o.source, o.notes,
               o.carried_forward, o.delivered_at, o.created_at
        FROM orders o
        WHERE o.business_id = ?
    """
    params = [biz_id]
    if active_only:
        sql += " AND o.status IN ('Pending', 'Confirmed')"
    if date_from:
        sql += " AND o.order_date >= ?"
        params.append(date_from)
    if date_to:
        sql += " AND o.order_date <= ?"
        params.append(date_to)
    if status and status != "All":
        sql += " AND o.status = ?"
        params.append(status)
    if client_id and client_id.isdigit():
        sql += " AND o.client_id = ?"
        params.append(int(client_id))
    sql += " ORDER BY o.order_date DESC, o.id DESC"
    orders = [dict(r) for r in con.execute(sql, params).fetchall()]

    if orders:
        order_ids = [o["id"] for o in orders]
        placeholders = ",".join("?" * len(order_ids))
        items = con.execute(
            f"SELECT * FROM order_items WHERE order_id IN ({placeholders}) ORDER BY id",
            order_ids,
        ).fetchall()
        by_order = {}
        for it in items:
            by_order.setdefault(it["order_id"], []).append(dict(it))
        for o in orders:
            o["items"] = by_order.get(o["id"], [])
    return orders


def _stock_summary(con, biz_id: int) -> dict:
    """Compute total available stock and stock gone out today in just 2 fast SQL queries."""
    today = today_iso()
    today_dmy = format_date_dmy(today)

    agg = con.execute(
        """
        SELECT
            COALESCE(SUM(CASE WHEN active = 1 AND track_stock = 1 THEN stock_qty ELSE 0 END), 0) AS total_available,
            COALESCE(SUM(CASE WHEN active = 1 AND track_stock = 1 AND stock_qty <= 5 THEN 1 ELSE 0 END), 0) AS low_stock_count,
            COALESCE(SUM(CASE WHEN active = 1 THEN 1 ELSE 0 END), 0) AS active_products
        FROM products
        WHERE business_id = ?
        """,
        (biz_id,),
    ).fetchone()

    rows_out = con.execute(
        """
        SELECT oi.product_id, o.status, COALESCE(SUM(oi.quantity_num), 0) AS qty
        FROM order_items oi
        JOIN orders o ON o.id = oi.order_id
        WHERE o.business_id = ?
          AND o.status != 'Cancelled'
          AND (o.order_date = ? OR o.delivered_at LIKE ?)
        GROUP BY oi.product_id, o.status
        """,
        (biz_id, today, f"{today_dmy}%"),
    ).fetchall()

    out_today_total = 0.0
    delivered_today = 0.0
    out_by_product = {}
    for r in rows_out:
        q = float(r["qty"] or 0)
        out_today_total += q
        if r["status"] == "Delivered":
            delivered_today += q
        if r["product_id"] is not None:
            out_by_product[r["product_id"]] = out_by_product.get(r["product_id"], 0.0) + q

    return {
        "total_available": float(agg["total_available"] or 0),
        "low_stock_count": int(agg["low_stock_count"] or 0),
        "active_products": int(agg["active_products"] or 0),
        "out_today_total": out_today_total,
        "delivered_today": delivered_today,
        "pending_today": max(0.0, out_today_total - delivered_today),
        "out_by_product": out_by_product,
    }


@app.route("/dashboard")
@login_required
def dashboard():
    biz_id = g.business["id"]
    date_from = request.args.get("from", "")
    date_to = request.args.get("to", "")
    status = request.args.get("status", "All")
    client_id = request.args.get("client", "")
    is_filtered = bool(date_from or date_to or (status and status != "All") or client_id)

    con = get_db()
    orders = _fetch_filtered_orders(con, biz_id, date_from, date_to, status, client_id)
    if is_filtered:
        active_deliveries = _fetch_filtered_orders(con, biz_id, "", "", "All", "", active_only=True)
    else:
        active_deliveries = [o for o in orders if o["status"] in ("Pending", "Confirmed")]

    clients = con.execute(
        "SELECT id, name FROM clients WHERE business_id = ? ORDER BY name", (biz_id,)
    ).fetchall()
    stock_sum = _stock_summary(con, biz_id)

    today = today_iso()
    today_dt = now_ist().date()
    if is_filtered:
        orders_today = con.execute(
            "SELECT COUNT(*) FROM orders WHERE business_id = ? AND order_date = ? AND status != 'Cancelled'",
            (biz_id, today),
        ).fetchone()[0]
    else:
        orders_today = sum(1 for o in orders if o["order_date"] == today and o["status"] != "Cancelled")
    con.close()

    for ao in active_deliveries:
        try:
            odt = date.fromisoformat(ao["order_date"])
            ao["days_open"] = max(0, (today_dt - odt).days)
        except ValueError:
            ao["days_open"] = 0

    stats = {
        "orders_today": orders_today,
        "active_undelivered": len(active_deliveries),
        "total_clients": len(clients),
        "active_products": stock_sum["active_products"],
        "total_available_stock": stock_sum["total_available"],
        "stock_out_today": stock_sum["out_today_total"],
        "delivered_today": stock_sum["delivered_today"],
        "low_stock": stock_sum["low_stock_count"],
        "packs_today": stock_sum["out_today_total"],
    }

    yesterday_iso = (today_dt - timedelta(days=1)).isoformat()
    week_ago_iso = (today_dt - timedelta(days=6)).isoformat()

    # Group orders by date (most recent date first)
    grouped_map = {}
    for o in orders:
        d = o["order_date"]
        if d not in grouped_map:
            grouped_map[d] = {
                "date": d,
                "date_display": format_date_dmy(d),
                "is_today": d == today,
                "is_yesterday": d == yesterday_iso,
                "orders": [],
                "active_count": 0,
                "total_qty": 0.0,
            }
        grp = grouped_map[d]
        grp["orders"].append(o)
        if o["status"] != "Cancelled":
            grp["active_count"] += 1
            for it in o["items"]:
                if it.get("quantity_num"):
                    grp["total_qty"] += float(it["quantity_num"])
    orders_by_date = list(grouped_map.values())

    return render_template(
        "dashboard.html",
        active_tab="orders",
        orders=orders,
        active_deliveries=active_deliveries,
        orders_by_date=orders_by_date,
        clients=clients,
        stats=stats,
        filters={"from": date_from, "to": date_to, "status": status, "client": client_id},
        quick_dates={"today": today, "yesterday": yesterday_iso, "week_ago": week_ago_iso},
    )


@app.route("/dashboard/orders/<int:order_id>/deliver", methods=["POST"])
@login_required
def mark_order_delivered(order_id):
    con = get_db()
    existing = con.execute(
        "SELECT status FROM orders WHERE id = ? AND business_id = ?",
        (order_id, g.business["id"]),
    ).fetchone()
    if existing:
        ts_disp = now_ist().strftime("%d/%m/%Y %I:%M %p")
        with con:
            if existing["status"] == "Cancelled":
                deduct_order_stock(con, order_id)
            con.execute(
                "UPDATE orders SET status = 'Delivered', delivered_at = ? WHERE id = ? AND business_id = ?",
                (ts_disp, order_id, g.business["id"]),
            )
    con.close()
    flash(f"Order #{order_id} marked as Delivered!", "success")
    return redirect(request.referrer or url_for("dashboard"))


@app.route("/dashboard/orders/<int:order_id>/status", methods=["POST"])
@login_required
def update_order_status(order_id):
    new_status = request.form.get("status", "")
    if new_status not in ("Pending", "Confirmed", "Delivered", "Cancelled"):
        abort(400)
    con = get_db()
    existing = con.execute(
        "SELECT status FROM orders WHERE id = ? AND business_id = ?",
        (order_id, g.business["id"]),
    ).fetchone()
    if existing:
        old_status = existing["status"]
        delivered_at = now_ist().strftime("%d/%m/%Y %I:%M %p") if new_status == "Delivered" else ""
        with con:
            if old_status != "Cancelled" and new_status == "Cancelled":
                restore_order_stock(con, order_id)
            elif old_status == "Cancelled" and new_status != "Cancelled":
                deduct_order_stock(con, order_id)
            con.execute(
                "UPDATE orders SET status = ?, delivered_at = ? WHERE id = ? AND business_id = ?",
                (new_status, delivered_at, order_id, g.business["id"]),
            )
    con.close()
    flash(f"Order #{order_id} marked as {new_status}.", "success")
    return redirect(request.referrer or url_for("dashboard"))


@app.route("/dashboard/orders/<int:order_id>/delete", methods=["POST"])
@login_required
def delete_order(order_id):
    con = get_db()
    existing = con.execute(
        "SELECT status FROM orders WHERE id = ? AND business_id = ?",
        (order_id, g.business["id"]),
    ).fetchone()
    if existing:
        with con:
            if existing["status"] != "Cancelled":
                restore_order_stock(con, order_id)
            con.execute("DELETE FROM orders WHERE id = ? AND business_id = ?", (order_id, g.business["id"]))
    con.close()
    flash(f"Order #{order_id} deleted.", "info")
    return redirect(request.referrer or url_for("dashboard"))


@app.route("/dashboard/export")
@login_required
def export_excel():
    biz_id = g.business["id"]
    date_from = request.args.get("from", "")
    date_to = request.args.get("to", "")
    status = request.args.get("status", "All")
    client_id = request.args.get("client", "")
    active_only = request.args.get("active_only") == "1"
    include_pick_list = request.args.get("picklist", "1") != "0"

    con = get_db()
    orders = _fetch_filtered_orders(con, biz_id, date_from, date_to, status, client_id, active_only=active_only)
    con.close()

    flat_rows = []
    for o in reversed(orders):  # chronological order in Excel
        for it in o["items"]:
            flat_rows.append(
                {
                    "order_date": o["order_date"],
                    "client_name": o["client_name"],
                    "product_name": it["product_name"],
                    "quantity_text": it["quantity_text"],
                    "quantity_num": it["quantity_num"],
                    "review_note": it["review_note"],
                    "status": o["status"],
                }
            )

    buf = build_orders_workbook(flat_rows, g.business["name"], include_pick_list=include_pick_list)
    filename = f"{g.business['slug']}-orders-{today_iso()}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------------------------------------------------------------------------
# Dashboard — Clients & WhatsApp Link Sharing
# ---------------------------------------------------------------------------

@app.route("/dashboard/clients", methods=["GET", "POST"])
@login_required
def clients():
    biz_id = g.business["id"]
    base = request.url_root.rstrip("/")
    shop_url = f"{base}/shop/{g.business['slug']}"
    con = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            name = request.form.get("name", "").strip()
            phone = "".join(ch for ch in request.form.get("phone", "") if ch.isdigit())
            notes = request.form.get("notes", "").strip()
            raw_user = request.form.get("username", "").strip().lower()
            raw_pass = request.form.get("password", "").strip()
            if not name:
                flash("Client name is required.", "error")
            else:
                base_u = slugify(raw_user or name).replace("-", "")[:18] or "client"
                username = base_u
                n = 2
                while con.execute(
                    "SELECT 1 FROM clients WHERE business_id = ? AND LOWER(username) = LOWER(?)",
                    (biz_id, username),
                ).fetchone():
                    username = f"{base_u}{n}"
                    n += 1
                temp_pass = raw_pass if len(raw_pass) >= 4 else generate_temp_password()
                try:
                    with con:
                        con.execute(
                            """
                            INSERT INTO clients (business_id, name, username, password_hash, phone, token, notes, created_at)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                biz_id,
                                name,
                                username,
                                generate_password_hash(temp_pass),
                                phone,
                                generate_client_token(),
                                notes,
                                now_ist().isoformat(timespec="seconds"),
                            ),
                        )
                    session["new_client_creds"] = {
                        "name": name,
                        "username": username,
                        "password": temp_pass,
                        "phone": phone,
                        "shop_url": shop_url,
                    }
                    flash(f"Created login for '{name}' (Username: {username}). Share their credentials below.", "success")
                except Exception:
                    flash(f"A client named '{name}' already exists.", "error")
        elif action == "reset_password":
            cid = request.form.get("client_id", type=int)
            crow = con.execute(
                "SELECT id, name, username, phone FROM clients WHERE id = ? AND business_id = ?",
                (cid, biz_id),
            ).fetchone()
            if crow:
                username = crow["username"] or slugify(crow["name"]).replace("-", "")[:18]
                temp_pass = generate_temp_password()
                with con:
                    con.execute(
                        "UPDATE clients SET username = ?, password_hash = ? WHERE id = ? AND business_id = ?",
                        (username, generate_password_hash(temp_pass), cid, biz_id),
                    )
                session["new_client_creds"] = {
                    "name": crow["name"],
                    "username": username,
                    "password": temp_pass,
                    "phone": crow["phone"] or "",
                    "shop_url": shop_url,
                }
                flash(f"Password reset for '{crow['name']}'. Share the new temporary password below.", "success")
        elif action == "delete":
            cid = request.form.get("client_id", type=int)
            with con:
                con.execute("DELETE FROM clients WHERE id = ? AND business_id = ?", (cid, biz_id))
            flash("Client removed.", "info")
        con.close()
        return redirect(url_for("clients"))

    rows = con.execute(
        """
        SELECT c.*,
               (SELECT COUNT(*) FROM orders o WHERE o.client_id = c.id) AS order_count,
               (SELECT MAX(o.order_date) FROM orders o WHERE o.client_id = c.id) AS last_order_date
        FROM clients c
        WHERE c.business_id = ?
        ORDER BY c.name
        """,
        (biz_id,),
    ).fetchall()
    con.close()

    client_list = []
    for r in rows:
        d = dict(r)
        msg = (
            f"Hi {d['name']}, please place your {g.business['name']} orders here:\n"
            f"Link: {shop_url}\n"
            f"Username: {d.get('username') or ''}\n"
            f"(Use your password to sign in. You can change your password anytime after logging in.)"
        )
        wa_base = f"https://wa.me/{d['phone']}" if d["phone"] else "https://wa.me/"
        d["whatsapp_share_url"] = f"{wa_base}?text={urllib.parse.quote(msg)}"
        client_list.append(d)

    new_creds = session.pop("new_client_creds", None)
    if new_creds:
        cmsg = (
            f"Hi {new_creds['name']}, your {g.business['name']} ordering account is ready!\n"
            f"Ordering Link: {new_creds['shop_url']}\n"
            f"Username: {new_creds['username']}\n"
            f"Password: {new_creds['password']}\n"
            f"(You can change your password anytime after signing in.)"
        )
        wa_base = f"https://wa.me/{new_creds['phone']}" if new_creds["phone"] else "https://wa.me/"
        new_creds["whatsapp_url"] = f"{wa_base}?text={urllib.parse.quote(cmsg)}"
        new_creds["copy_text"] = cmsg

    return render_template(
        "clients.html",
        active_tab="clients",
        clients=client_list,
        shop_url=shop_url,
        new_creds=new_creds,
    )


@app.route("/dashboard/shop-qr")
@login_required
def shop_qr():
    shop_url = f"{request.url_root.rstrip('/')}/shop/{g.business['slug']}"
    qr = segno.make(shop_url, error="m")
    buf = io.BytesIO()
    qr.save(buf, kind="png", scale=8, border=2, dark="#0f172a")
    buf.seek(0)
    as_dl = request.args.get("download") == "1"
    return send_file(
        buf,
        mimetype="image/png",
        as_attachment=as_dl,
        download_name=f"{g.business['slug']}-order-portal-qr.png",
    )


@app.route("/dashboard/clients/<int:client_id>/qr")
@login_required
def client_qr(client_id):
    con = get_db()
    c = con.execute(
        "SELECT name, token FROM clients WHERE id = ? AND business_id = ?",
        (client_id, g.business["id"]),
    ).fetchone()
    con.close()
    if not c:
        abort(404)
    order_url = f"{request.url_root.rstrip('/')}/o/{g.business['slug']}/{c['token']}"
    qr = segno.make(order_url, error="m")
    buf = io.BytesIO()
    qr.save(buf, kind="png", scale=8, border=2, dark="#0f172a")
    buf.seek(0)
    as_dl = request.args.get("download") == "1"
    safe_name = slugify(c["name"])
    return send_file(
        buf,
        mimetype="image/png",
        as_attachment=as_dl,
        download_name=f"{g.business['slug']}-{safe_name}-qr.png",
    )


# ---------------------------------------------------------------------------
# Dashboard — Product Catalog
# ---------------------------------------------------------------------------

@app.route("/dashboard/products", methods=["GET", "POST"])
@login_required
def products():
    biz_id = g.business["id"]
    con = get_db()
    if request.method == "POST":
        action = request.form.get("action", "add")
        if action == "add":
            name = request.form.get("name", "").strip()
            category = request.form.get("category", "General").strip() or "General"
            unit = request.form.get("unit", g.business["default_unit"]).strip() or "kg"
            try:
                stock_qty = max(0.0, float(request.form.get("stock_qty", "50") or 0))
            except ValueError:
                stock_qty = 0.0
            if name:
                try:
                    with con:
                        con.execute(
                            "INSERT INTO products (business_id, name, category, unit, stock_qty, track_stock) VALUES (?, ?, ?, ?, ?, 1)",
                            (biz_id, name, category, unit, stock_qty),
                        )
                    flash(f"Added product '{name}' with stock {int(stock_qty) if stock_qty.is_integer() else stock_qty} {unit}.", "success")
                except Exception:
                    flash(f"Product '{name}' already exists.", "error")
        elif action == "bulk":
            raw = request.form.get("bulk_text", "")
            category = request.form.get("bulk_category", "General").strip() or "General"
            unit = request.form.get("bulk_unit", g.business["default_unit"]).strip() or "kg"
            try:
                stock_qty = max(0.0, float(request.form.get("bulk_stock", "50") or 0))
            except ValueError:
                stock_qty = 0.0
            added = 0
            with con:
                for line in raw.splitlines():
                    pname = line.strip()
                    if not pname:
                        continue
                    cur = con.execute(
                        "INSERT INTO products (business_id, name, category, unit, stock_qty, track_stock) VALUES (?, ?, ?, ?, ?, 1) ON CONFLICT (business_id, name) DO NOTHING",
                        (biz_id, pname, category, unit, stock_qty),
                    )
                    added += cur.rowcount
            flash(f"Imported {added} new products.", "success")
        elif action == "save_stock":
            updates = []
            unit_updates = []
            name_updates = []
            for key, val in request.form.items():
                if key.startswith("stock_"):
                    pid_str = key[6:]
                    if not pid_str.isdigit():
                        continue
                    try:
                        new_qty = max(0.0, float(val.strip() or 0))
                    except ValueError:
                        continue
                    updates.append((int(pid_str), new_qty))
                elif key.startswith("unit_"):
                    pid_str = key[5:]
                    if not pid_str.isdigit():
                        continue
                    u_val = val.strip()
                    if u_val:
                        unit_updates.append((int(pid_str), u_val))
                elif key.startswith("name_"):
                    pid_str = key[5:]
                    if not pid_str.isdigit():
                        continue
                    n_val = val.strip()
                    if n_val:
                        name_updates.append((int(pid_str), n_val))
            with con:
                if updates:
                    case_clauses = " ".join("WHEN ? THEN ?" for _ in updates)
                    in_placeholders = ",".join("?" for _ in updates)
                    params = []
                    for pid, qty in updates:
                        params.extend([pid, qty])
                    params.append(biz_id)
                    params.extend(pid for pid, _ in updates)
                    con.execute(
                        f"UPDATE products SET stock_qty = CASE id {case_clauses} END WHERE business_id = ? AND id IN ({in_placeholders})",
                        params,
                    )
                if unit_updates:
                    u_cases = " ".join("WHEN ? THEN ?" for _ in unit_updates)
                    u_in = ",".join("?" for _ in unit_updates)
                    u_params = []
                    for pid, u_val in unit_updates:
                        u_params.extend([pid, u_val])
                    u_params.append(biz_id)
                    u_params.extend(pid for pid, _ in unit_updates)
                    con.execute(
                        f"UPDATE products SET unit = CASE id {u_cases} END WHERE business_id = ? AND id IN ({u_in})",
                        u_params,
                    )
                if name_updates:
                    existing_names = {
                        r["id"]: r["name"]
                        for r in con.execute("SELECT id, name FROM products WHERE business_id = ?", (biz_id,)).fetchall()
                    }
                    changed_names = [
                        (pid, n_val)
                        for pid, n_val in name_updates
                        if pid in existing_names and existing_names[pid] != n_val
                    ]
                    for pid, n_val in changed_names:
                        try:
                            con.execute(
                                "UPDATE products SET name = ? WHERE id = ? AND business_id = ?",
                                (n_val, pid, biz_id),
                            )
                        except Exception:
                            flash(f"Skipped renaming to '{n_val}' because that name already exists.", "warning")
            flash(f"Saved changes for {len(updates)} product(s).", "success")
        elif action == "set_all_units":
            new_unit = request.form.get("bulk_set_unit", "box").strip() or "box"
            with con:
                con.execute("UPDATE products SET unit = ? WHERE business_id = ?", (new_unit, biz_id))
                con.execute("UPDATE businesses SET default_unit = ? WHERE id = ?", (new_unit, biz_id))
            _invalidate_biz_cache(biz_id)
            flash(f"Updated all products and default unit to '{new_unit}'.", "success")
        elif action == "parse_stock_file":
            uploaded = request.files.get("stock_file")
            if not uploaded or not uploaded.filename:
                flash("Please choose a PDF, Excel (.xlsx), CSV, or image file.", "error")
            else:
                existing_rows = [
                    dict(r)
                    for r in con.execute(
                        "SELECT id, name, category, unit, stock_qty FROM products WHERE business_id = ?",
                        (biz_id,),
                    ).fetchall()
                ]
                parsed_res = extract_stock_items(
                    uploaded.read(),
                    uploaded.filename,
                    existing_rows,
                    default_unit=g.business["default_unit"] or "kg",
                )
                for w in parsed_res["warnings"]:
                    flash(w, "warning")
                if not parsed_res["items"]:
                    flash("No product & quantity rows were detected in that file.", "warning")
                else:
                    product_rows = con.execute(
                        "SELECT * FROM products WHERE business_id = ? ORDER BY active DESC, sort_order, name",
                        (biz_id,),
                    ).fetchall()
                    stock_sum = _stock_summary(con, biz_id)
                    con.close()
                    return render_template(
                        "products.html",
                        active_tab="products",
                        products=product_rows,
                        stock_summary=stock_sum,
                        import_preview=parsed_res["items"],
                        import_filename=uploaded.filename,
                        ocr_used=parsed_res["ocr_used"],
                    )
        elif action == "commit_stock_import":
            payload = request.form.get("import_json", "[]")
            try:
                items = json.loads(payload)
            except json.JSONDecodeError:
                items = []
            added_new = 0
            updated_existing = 0
            with con:
                for it in items:
                    if not it.get("include", True):
                        continue
                    mode = it.get("mode", "add")
                    name = (it.get("name") or "").strip()
                    unit = (it.get("unit") or g.business["default_unit"] or "kg").strip()
                    category = (it.get("category") or "General").strip() or "General"
                    try:
                        qty = max(0.0, float(it.get("qty") or 0))
                    except (TypeError, ValueError):
                        continue
                    matched_id = it.get("matched_id")
                    if matched_id and mode in ("add", "set"):
                        if mode == "add":
                            con.execute(
                                "UPDATE products SET stock_qty = stock_qty + ?, active = 1 WHERE id = ? AND business_id = ?",
                                (qty, int(matched_id), biz_id),
                            )
                        else:
                            con.execute(
                                "UPDATE products SET stock_qty = ?, active = 1 WHERE id = ? AND business_id = ?",
                                (qty, int(matched_id), biz_id),
                            )
                        updated_existing += 1
                    elif name:
                        existing = con.execute(
                            "SELECT id FROM products WHERE business_id = ? AND LOWER(name) = LOWER(?)",
                            (biz_id, name),
                        ).fetchone()
                        if existing:
                            con.execute(
                                "UPDATE products SET stock_qty = stock_qty + ?, active = 1 WHERE id = ?",
                                (qty, existing["id"]),
                            )
                            updated_existing += 1
                        else:
                            con.execute(
                                "INSERT INTO products (business_id, name, category, unit, stock_qty, track_stock, active) VALUES (?, ?, ?, ?, ?, 1, 1)",
                                (biz_id, name, category, unit, qty),
                            )
                            added_new += 1
            flash(
                f"Stock import applied: {updated_existing} existing product(s) updated, {added_new} new product(s) added.",
                "success",
            )
        elif action == "upload_image":
            pid = request.form.get("product_id", type=int)
            img_file = request.files.get("product_image")
            if pid and img_file and img_file.filename:
                try:
                    im = Image.open(img_file.stream).convert("RGB")
                    # Center-crop square and resize to 240x240 JPEG (~12 KB) stored directly in DB
                    w, h = im.size
                    side = min(w, h)
                    im = im.crop(((w - side) // 2, (h - side) // 2, (w + side) // 2, (h + side) // 2))
                    im = im.resize((240, 240), Image.Resampling.LANCZOS)
                    out = io.BytesIO()
                    im.save(out, format="JPEG", quality=82, optimize=True)
                    data_uri = "data:image/jpeg;base64," + base64.b64encode(out.getvalue()).decode("ascii")
                    with con:
                        con.execute(
                            "UPDATE products SET image_url = ? WHERE id = ? AND business_id = ?",
                            (data_uri, pid, biz_id),
                        )
                    flash("Product photo updated!", "success")
                except Exception:
                    flash("Could not process that image file. Please upload a JPG, PNG, or WebP.", "error")
        elif action == "toggle":
            pid = request.form.get("product_id", type=int)
            with con:
                con.execute(
                    "UPDATE products SET active = CASE WHEN active = 1 THEN 0 ELSE 1 END WHERE id = ? AND business_id = ?",
                    (pid, biz_id),
                )
        elif action == "delete":
            pid = request.form.get("product_id", type=int)
            with con:
                con.execute("DELETE FROM products WHERE id = ? AND business_id = ?", (pid, biz_id))
            flash("Product deleted.", "info")
        con.close()
        return redirect(url_for("products"))

    product_rows = con.execute(
        "SELECT * FROM products WHERE business_id = ? ORDER BY active DESC, sort_order, name",
        (biz_id,),
    ).fetchall()
    stock_sum = _stock_summary(con, biz_id)
    con.close()
    return render_template("products.html", active_tab="products", products=product_rows, stock_summary=stock_sum)


# ---------------------------------------------------------------------------
# Dashboard — Date-Wise Stock Gone Out Analysis
# ---------------------------------------------------------------------------

def _build_datewise_stock_out(con, biz_id: int, date_from: str, date_to: str, product_filter: str, status_filter: str):
    sql = """
        SELECT o.order_date, o.id AS order_id, o.status, oi.product_name, oi.quantity_num, oi.quantity_text
        FROM order_items oi
        JOIN orders o ON o.id = oi.order_id
        WHERE o.business_id = ? AND o.status != 'Cancelled'
    """
    params = [biz_id]
    if date_from:
        sql += " AND o.order_date >= ?"
        params.append(date_from)
    if date_to:
        sql += " AND o.order_date <= ?"
        params.append(date_to)
    if product_filter:
        sql += " AND LOWER(oi.product_name) = LOWER(?)"
        params.append(product_filter)
    if status_filter == "Delivered":
        sql += " AND o.status = 'Delivered'"
    elif status_filter == "Pending":
        sql += " AND o.status IN ('Pending', 'Confirmed')"
    sql += " ORDER BY o.order_date DESC, oi.product_name ASC"

    rows = con.execute(sql, params).fetchall()

    by_date = {}
    product_totals = {}
    grand_total = 0.0
    grand_delivered = 0.0
    grand_pending = 0.0

    for r in rows:
        d = r["order_date"]
        q = float(r["quantity_num"] or 0)
        parts = (r["quantity_text"] or "").split(" ", 1)
        unit = parts[1].strip() if len(parts) > 1 else "units"
        pname = r["product_name"]
        is_del = r["status"] == "Delivered"

        if d not in by_date:
            by_date[d] = {
                "date": d,
                "date_display": format_date_dmy(d),
                "total_qty": 0.0,
                "delivered_qty": 0.0,
                "pending_qty": 0.0,
                "order_ids": set(),
                "prod_map": {},
            }
        gday = by_date[d]
        gday["total_qty"] += q
        if is_del:
            gday["delivered_qty"] += q
            grand_delivered += q
        else:
            gday["pending_qty"] += q
            grand_pending += q
        grand_total += q
        gday["order_ids"].add(r["order_id"])

        pkey = (pname, unit)
        if pkey not in gday["prod_map"]:
            gday["prod_map"][pkey] = {
                "product_name": pname,
                "unit": unit,
                "total_qty": 0.0,
                "delivered_qty": 0.0,
                "pending_qty": 0.0,
                "order_ids": set(),
            }
        pm = gday["prod_map"][pkey]
        pm["total_qty"] += q
        if is_del:
            pm["delivered_qty"] += q
        else:
            pm["pending_qty"] += q
        pm["order_ids"].add(r["order_id"])

        product_totals[pname] = product_totals.get(pname, 0.0) + q

    daily_groups = []
    max_day_qty = max((g["total_qty"] for g in by_date.values()), default=0.0)
    for gday in by_date.values():
        prods = []
        for pm in sorted(gday["prod_map"].values(), key=lambda x: -x["total_qty"]):
            prods.append(
                {
                    "product_name": pm["product_name"],
                    "unit": pm["unit"],
                    "total_qty": pm["total_qty"],
                    "delivered_qty": pm["delivered_qty"],
                    "pending_qty": pm["pending_qty"],
                    "order_count": len(pm["order_ids"]),
                }
            )
        daily_groups.append(
            {
                "date": gday["date"],
                "date_display": gday["date_display"],
                "total_qty": gday["total_qty"],
                "delivered_qty": gday["delivered_qty"],
                "pending_qty": gday["pending_qty"],
                "order_count": len(gday["order_ids"]),
                "bar_pct": round((gday["total_qty"] / max_day_qty) * 100, 1) if max_day_qty > 0 else 0,
                "products": prods,
            }
        )

    top_product = max(product_totals.items(), key=lambda kv: kv[1]) if product_totals else None
    avg_per_day = round(grand_total / len(daily_groups), 1) if daily_groups else 0.0
    summary = {
        "grand_total": grand_total,
        "grand_delivered": grand_delivered,
        "grand_pending": grand_pending,
        "days_count": len(daily_groups),
        "avg_per_day": avg_per_day,
        "top_product_name": top_product[0] if top_product else "—",
        "top_product_qty": top_product[1] if top_product else 0,
    }
    return daily_groups, summary


@app.route("/dashboard/stock-report")
@login_required
def stock_report():
    biz_id = g.business["id"]
    date_from = request.args.get("from", "")
    date_to = request.args.get("to", "")
    product_filter = request.args.get("product", "")
    status_filter = request.args.get("status", "All")

    con = get_db()
    daily_groups, summary = _build_datewise_stock_out(
        con, biz_id, date_from, date_to, product_filter, status_filter
    )
    all_products = [
        r["name"]
        for r in con.execute(
            "SELECT DISTINCT product_name AS name FROM order_items oi JOIN orders o ON o.id = oi.order_id WHERE o.business_id = ? ORDER BY name",
            (biz_id,),
        ).fetchall()
    ]
    con.close()

    today_dt = now_ist().date()
    quick_dates = {
        "today": today_dt.isoformat(),
        "week_ago": (today_dt - timedelta(days=6)).isoformat(),
        "month_ago": (today_dt - timedelta(days=29)).isoformat(),
    }

    return render_template(
        "stock_report.html",
        active_tab="stock_report",
        daily_groups=daily_groups,
        summary=summary,
        all_products=all_products,
        filters={"from": date_from, "to": date_to, "product": product_filter, "status": status_filter},
        quick_dates=quick_dates,
    )


@app.route("/dashboard/stock-report/export")
@login_required
def export_stock_report():
    biz_id = g.business["id"]
    date_from = request.args.get("from", "")
    date_to = request.args.get("to", "")
    product_filter = request.args.get("product", "")
    status_filter = request.args.get("status", "All")

    con = get_db()
    daily_groups, _ = _build_datewise_stock_out(
        con, biz_id, date_from, date_to, product_filter, status_filter
    )
    con.close()

    buf = build_stock_report_workbook(daily_groups, g.business["name"])
    filename = f"{g.business['slug']}-stock-out-report-{today_iso()}.xlsx"
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------------------------------------------------------------------------
# Dashboard — WhatsApp Chat Import (Optional Bridge for Legacy Orders)
# ---------------------------------------------------------------------------

@app.route("/dashboard/import", methods=["GET", "POST"])
@login_required
def whatsapp_import():
    biz_id = g.business["id"]
    con = get_db()
    catalog = [
        r["name"]
        for r in con.execute(
            "SELECT name FROM products WHERE business_id = ? AND active = 1 ORDER BY sort_order, name",
            (biz_id,),
        ).fetchall()
    ]

    parsed = None
    if request.method == "POST":
        action = request.form.get("action", "parse")
        if action == "parse":
            text = request.form.get("chat_text", "")
            uploaded = request.files.get("chat_file")
            if uploaded and uploaded.filename:
                text = uploaded.read().decode("utf-8-sig", errors="replace")
            if not text.strip():
                flash("Please paste chat text or upload a WhatsApp .txt export.", "error")
            else:
                parsed = parse_whatsapp_text(text, catalog, own_names={g.business["name"]})
                if not parsed:
                    flash("No order lines were detected in that chat.", "warning")
        elif action == "commit":
            payload = request.form.get("rows_json", "[]")
            try:
                rows = json.loads(payload)
            except json.JSONDecodeError:
                rows = []

            if rows:
                grouped = {}
                for r in rows:
                    if not r.get("include", True):
                        continue
                    key = (r.get("date") or today_iso(), (r.get("client") or "WhatsApp Client").strip())
                    grouped.setdefault(key, []).append(r)

                prod_map = {
                    r["name"].lower(): r["id"]
                    for r in con.execute("SELECT id, name FROM products WHERE business_id = ?", (biz_id,)).fetchall()
                }
                client_map = {
                    r["name"].lower(): r["id"]
                    for r in con.execute("SELECT id, name FROM clients WHERE business_id = ?", (biz_id,)).fetchall()
                }
                ts = now_ist().isoformat(timespec="seconds")
                saved_orders = 0
                with con:
                    for (odate, cname), items in grouped.items():
                        cid = client_map.get(cname.lower())
                        cur = con.execute(
                            """
                            INSERT INTO orders (business_id, client_id, client_name, order_date, status, source, notes, created_at)
                            VALUES (?, ?, ?, ?, 'Pending', 'WhatsApp Import', '', ?)
                            """,
                            (biz_id, cid, cname, odate, ts),
                        )
                        oid = cur.lastrowid
                        for it in items:
                            pname = (it.get("product") or "").strip()
                            qtext = str(it.get("quantity_text") or "").strip()
                            qnum = it.get("quantity_num")
                            try:
                                qnum = float(qnum) if qnum not in (None, "") else None
                            except ValueError:
                                qnum = None
                            con.execute(
                                """
                                INSERT INTO order_items (order_id, product_id, product_name, quantity_num, quantity_text, review_note)
                                VALUES (?, ?, ?, ?, ?, ?)
                                """,
                                (oid, prod_map.get(pname.lower()), pname, qnum, qtext, it.get("note", "")),
                            )
                        saved_orders += 1
                con.close()
                flash(f"Imported {saved_orders} order(s) from WhatsApp chat.", "success")
                return redirect(url_for("dashboard"))

    con.close()
    return render_template("whatsapp_import.html", active_tab="import", parsed=parsed, catalog=catalog)


# ---------------------------------------------------------------------------
# Dashboard — Settings
# ---------------------------------------------------------------------------

@app.route("/dashboard/settings", methods=["GET", "POST"])
@login_required
def settings():
    if request.method == "POST":
        name = request.form.get("name", "").strip() or g.business["name"]
        whatsapp = "".join(ch for ch in request.form.get("whatsapp_number", "") if ch.isdigit())
        default_unit = request.form.get("default_unit", "kg").strip() or "kg"
        accent = request.form.get("accent_color", "#0f766e").strip() or "#0f766e"
        cutoff = request.form.get("order_cutoff_hour", type=int)
        if cutoff is None or cutoff < 0 or cutoff > 24:
            cutoff = 18
        con = get_db()
        with con:
            con.execute(
                "UPDATE businesses SET name = ?, whatsapp_number = ?, default_unit = ?, accent_color = ?, order_cutoff_hour = ? WHERE id = ?",
                (name, whatsapp, default_unit, accent, cutoff, g.business["id"]),
            )
        con.close()
        _invalidate_biz_cache(g.business["id"])
        flash("Workspace settings updated.", "success")
        return redirect(url_for("settings"))
    return render_template("settings.html", active_tab="settings")


# ---------------------------------------------------------------------------
# Client Ordering Portal — 1 Shared Link per Business + Client Login
# ---------------------------------------------------------------------------

def _get_logged_in_client(con, biz_id: int):
    cid = session.get("client_id")
    cbiz = session.get("client_business_id")
    if not cid or cbiz != biz_id:
        return None
    return con.execute(
        "SELECT * FROM clients WHERE id = ? AND business_id = ? AND active = 1",
        (cid, biz_id),
    ).fetchone()


@app.route("/o/<slug>/<token>", methods=["GET", "POST"])
def legacy_client_link(slug, token):
    """Redirect legacy direct token links to the shared shop catalog."""
    return redirect(url_for("shop_portal", slug=slug))


@app.route("/shop/<slug>/login", methods=["GET", "POST"])
def shop_login(slug):
    con = get_db()
    biz = con.execute("SELECT * FROM businesses WHERE slug = ?", (slug,)).fetchone()
    if not biz:
        con.close()
        abort(404)

    if _get_logged_in_client(con, biz["id"]):
        con.close()
        return redirect(url_for("shop_portal", slug=slug))

    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "")
        c = con.execute(
            "SELECT * FROM clients WHERE business_id = ? AND LOWER(username) = ? AND active = 1",
            (biz["id"], username),
        ).fetchone()
        con.close()
        if c and c["password_hash"] and check_password_hash(c["password_hash"], password):
            session.permanent = True
            session["client_id"] = c["id"]
            session["client_business_id"] = biz["id"]
            return redirect(url_for("shop_portal", slug=slug))
        flash("Invalid username or password.", "error")
        return render_template("client_login.html", biz=biz, username=username)

    con.close()
    return render_template("client_login.html", biz=biz, username="")


@app.route("/shop/<slug>/logout", methods=["POST"])
def shop_logout(slug):
    session.pop("client_id", None)
    session.pop("client_business_id", None)
    flash("You have been signed out.", "info")
    return redirect(url_for("shop_login", slug=slug))


@app.route("/shop/<slug>/password", methods=["POST"])
def shop_change_password(slug):
    con = get_db()
    biz = con.execute("SELECT * FROM businesses WHERE slug = ?", (slug,)).fetchone()
    if not biz:
        con.close()
        abort(404)
    client = _get_logged_in_client(con, biz["id"])
    if not client:
        con.close()
        return redirect(url_for("shop_login", slug=slug))

    current_pw = request.form.get("current_password", "")
    new_pw = request.form.get("new_password", "")
    confirm_pw = request.form.get("confirm_password", "")

    if not check_password_hash(client["password_hash"], current_pw):
        flash("Current password is incorrect.", "error")
    elif len(new_pw) < 6:
        flash("New password must be at least 6 characters.", "error")
    elif new_pw != confirm_pw:
        flash("New password and confirmation do not match.", "error")
    else:
        with con:
            con.execute(
                "UPDATE clients SET password_hash = ? WHERE id = ?",
                (generate_password_hash(new_pw), client["id"]),
            )
        flash("Your password has been updated successfully!", "success")
    con.close()
    return redirect(url_for("shop_portal", slug=slug))


@app.route("/shop/<slug>", methods=["GET", "POST"])
def shop_portal(slug):
    con = get_db()
    biz = con.execute("SELECT * FROM businesses WHERE slug = ?", (slug,)).fetchone()
    if not biz:
        con.close()
        abort(404)
    # Optional login: clients can browse & place orders immediately without logging in,
    # or sign in to view their private order history & Repeat Last Order.
    client = _get_logged_in_client(con, biz["id"])

    products_rows = con.execute(
        "SELECT * FROM products WHERE business_id = ? AND active = 1 ORDER BY sort_order, name",
        (biz["id"],),
    ).fetchall()

    if request.method == "POST":
        notes = request.form.get("notes", "").strip()
        edit_order_id = request.form.get("edit_order_id", type=int) if client else None
        if client:
            client_id = client["id"]
            client_name = client["name"]
            client_phone = client["phone"] or ""
        else:
            client_name = request.form.get("client_name", "").strip()
            client_phone = "".join(ch for ch in request.form.get("client_phone", "") if ch.isdigit())
            if not client_name:
                flash("Please enter your Name or Shop Name to place the order.", "error")
                con.close()
                return redirect(url_for("shop_portal", slug=slug))
            # Link to existing client if name or phone matches, otherwise keep client_id None (guest order)
            matched_client = None
            if client_phone:
                matched_client = con.execute(
                    "SELECT id, name FROM clients WHERE business_id = ? AND phone = ?",
                    (biz["id"], client_phone),
                ).fetchone()
            if not matched_client:
                matched_client = con.execute(
                    "SELECT id, name FROM clients WHERE business_id = ? AND LOWER(name) = LOWER(?)",
                    (biz["id"], client_name),
                ).fetchone()
            client_id = matched_client["id"] if matched_client else None
            if client_phone and not notes:
                notes = f"Phone: {client_phone}"
            elif client_phone and client_phone not in notes:
                notes = f"Phone: {client_phone} | {notes}"

        lines = []
        for p in products_rows:
            raw_qty = request.form.get(f"qty_{p['id']}", "").strip()
            unit = request.form.get(f"unit_{p['id']}", "").strip() or p["unit"] or biz["default_unit"]
            try:
                qty_val = float(raw_qty) if raw_qty else 0.0
            except ValueError:
                qty_val = 0.0
            if 0 < qty_val <= 9999:
                qty_disp = str(int(qty_val)) if qty_val.is_integer() else f"{qty_val:g}"
                qty_text = f"{qty_disp} {unit}".strip()
                lines.append((p["id"], p["name"], qty_val, qty_text))

        if not lines:
            flash("Please add at least one product to your cart.", "error")
            con.close()
            return redirect(url_for("shop_portal", slug=slug))

        ts = now_ist().isoformat(timespec="seconds")
        error_msg = None
        success_msg = None
        placed_summary = None
        with con:
            if edit_order_id and client:
                existing = con.execute(
                    "SELECT id FROM orders WHERE id = ? AND client_id = ? AND status = 'Pending'",
                    (edit_order_id, client["id"]),
                ).fetchone()
                if not existing:
                    error_msg = ("Only pending orders can be edited.", "warning")
                else:
                    restore_order_stock(con, edit_order_id)

            if not error_msg:
                stock_errors = []
                for pid, pname, qval, _qtext in lines:
                    prow = con.execute(
                        "SELECT stock_qty, track_stock, unit FROM products WHERE id = ?", (pid,)
                    ).fetchone()
                    if prow and prow["track_stock"] and qval > float(prow["stock_qty"] or 0):
                        stock_errors.append(pname)

                if stock_errors:
                    if edit_order_id:
                        deduct_order_stock(con, edit_order_id)
                    error_msg = (
                        "Requested quantity is currently unavailable for: "
                        + ", ".join(stock_errors)
                        + ". Please reduce the quantity or contact us.",
                        "error",
                    )
                elif edit_order_id:
                    con.execute("UPDATE orders SET notes = ? WHERE id = ?", (notes, edit_order_id))
                    con.execute("DELETE FROM order_items WHERE order_id = ?", (edit_order_id,))
                    con.executemany(
                        "INSERT INTO order_items (order_id, product_id, product_name, quantity_num, quantity_text, review_note) VALUES (?, ?, ?, ?, ?, '')",
                        [(edit_order_id, pid, pname, qval, qtext) for pid, pname, qval, qtext in lines],
                    )
                    deduct_order_stock(con, edit_order_id)
                    success_msg = f"Order #{edit_order_id} updated successfully!"
                else:
                    cutoff_hr = biz["order_cutoff_hour"] if biz["order_cutoff_hour"] is not None else 18
                    sched_date, is_next_day = scheduled_order_date(cutoff_hr)
                    cur = con.execute(
                        """
                        INSERT INTO orders (business_id, client_id, client_name, order_date, status, source, notes, carried_forward, created_at)
                        VALUES (?, ?, ?, ?, 'Pending', 'Portal', ?, ?, ?)
                        """,
                        (biz["id"], client_id, client_name, sched_date, notes, 1 if is_next_day else 0, ts),
                    )
                    oid = cur.lastrowid
                    con.executemany(
                        "INSERT INTO order_items (order_id, product_id, product_name, quantity_num, quantity_text, review_note) VALUES (?, ?, ?, ?, ?, '')",
                        [(oid, pid, pname, qval, qtext) for pid, pname, qval, qtext in lines],
                    )
                    deduct_order_stock(con, oid)
                    if is_next_day:
                        success_msg = (
                            f"Order #{oid} placed! Scheduled for next-day delivery on {format_date_dmy(sched_date)}."
                        )
                    else:
                        success_msg = f"Order #{oid} placed! Thank you, {client_name}."
                    # Build optional WhatsApp copy message
                    wa_lines = [f"New Order #{oid} — {client_name} ({format_date_dmy(sched_date)})"]
                    for _pid, pname, _qval, qtext in lines:
                        wa_lines.append(f"• {pname}: {qtext}")
                    if notes:
                        wa_lines.append(f"Note: {notes}")
                    wa_num = biz["whatsapp_number"] or ""
                    wa_url = (
                        f"https://wa.me/{wa_num}?text={urllib.parse.quote(chr(10).join(wa_lines))}"
                        if wa_num
                        else ""
                    )
                    placed_summary = {"order_id": oid, "client_name": client_name, "wa_url": wa_url}
        con.close()
        if error_msg:
            flash(error_msg[0], error_msg[1])
            return redirect(url_for("shop_portal", slug=slug))
        if placed_summary:
            session["last_placed_order"] = placed_summary
        flash(success_msg, "success")
        return redirect(url_for("shop_portal", slug=slug, placed="1"))

    # Private order history ONLY shown if client has signed in with username/password
    recent_orders = []
    last_order_map = {}
    if client:
        recent_orders = [
            dict(r)
            for r in con.execute(
                "SELECT * FROM orders WHERE client_id = ? ORDER BY id DESC LIMIT 10",
                (client["id"],),
            ).fetchall()
        ]
        for o in recent_orders:
            its = [
                dict(r)
                for r in con.execute("SELECT * FROM order_items WHERE order_id = ?", (o["id"],)).fetchall()
            ]
            o["items"] = its
            if not last_order_map and o["status"] != "Cancelled":
                for it in its:
                    if it["product_id"] and it["quantity_num"]:
                        parts = (it["quantity_text"] or "").split(" ", 1)
                        unit_part = parts[1].strip() if len(parts) > 1 else ""
                        qval = int(it["quantity_num"]) if float(it["quantity_num"]).is_integer() else it["quantity_num"]
                        last_order_map[it["product_id"]] = {"qty": qval, "unit": unit_part}

    categories = []
    for p in products_rows:
        if p["category"] not in categories:
            categories.append(p["category"])

    con.close()
    last_placed = session.pop("last_placed_order", None)
    return render_template(
        "client_portal.html",
        biz=biz,
        client=client,
        products=products_rows,
        categories=categories,
        recent_orders=recent_orders,
        last_order_json=json.dumps(last_order_map),
        last_placed=last_placed,
    )


@app.route("/shop/<slug>/cancel/<int:order_id>", methods=["POST"])
def shop_cancel_order(slug, order_id):
    con = get_db()
    biz = con.execute("SELECT id FROM businesses WHERE slug = ?", (slug,)).fetchone()
    if not biz:
        con.close()
        abort(404)
    client = _get_logged_in_client(con, biz["id"])
    if not client:
        con.close()
        return redirect(url_for("shop_login", slug=slug))
    with con:
        cur = con.execute(
            "UPDATE orders SET status = 'Cancelled' WHERE id = ? AND client_id = ? AND status = 'Pending'",
            (order_id, client["id"]),
        )
        if cur.rowcount:
            restore_order_stock(con, order_id)
    con.close()
    if cur.rowcount:
        flash(f"Order #{order_id} was cancelled.", "info")
    else:
        flash("This order can no longer be cancelled.", "warning")
    return redirect(url_for("shop_portal", slug=slug))


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)

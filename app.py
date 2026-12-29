import csv
from datetime import date, datetime, timedelta, timezone
from functools import wraps
import io
import json
import math
import os
import sqlite3
from pathlib import Path
from flask import Flask, Response, abort, redirect, render_template, request, session, url_for
from openpyxl import Workbook
from werkzeug.security import check_password_hash

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "dev-grocery-inventory-secret-key")
DB_PATH = Path(__file__).parent / "inventory.db"
VALID_CATEGORIES = (
    "Grocery",
    "Cooking",
    "Masala",
    "Personal Care",
    "Household Cleaning",
    "Snacks",
    "Beverages",
    "Baby Products",
)
VALID_UNITS = (
    ("kg", "Kilogram (kg)"),
    ("L", "Liter (L)"),
    ("PCS", "Pieces (PCS)"),
    ("Packet", "Packet"),
    ("Bottle", "Bottle"),
    ("Box", "Box"),
)
VALID_UNIT_VALUES = tuple(u[0] for u in VALID_UNITS)
FRACTIONAL_UNITS = {"kg", "L"}
DEFAULT_MIN_STOCK_THRESHOLD = 10
DEFAULT_EXPIRY_ALERT_DAYS = 7
ADJUSTMENT_REASONS = (
    "Damaged",
    "Expired",
    "Theft / Loss",
    "Stocktake Correction",
    "Returned to Supplier",
    "Found / Surplus",
    "Other",
)


def ensure_categories_table(conn: sqlite3.Connection) -> None:
    """Create or migrate the categories table with parent_id and is_active, seeding defaults on first creation."""
    existed = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='categories'"
    ).fetchone() is not None
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            description TEXT,
            parent_id INTEGER,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        )
        """
    )
    existing_cols = {
        row["name"] for row in conn.execute("PRAGMA table_info(categories)").fetchall()
    }
    if "parent_id" not in existing_cols:
        conn.execute("ALTER TABLE categories ADD COLUMN parent_id INTEGER")
    if "is_active" not in existing_cols:
        conn.execute("ALTER TABLE categories ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")

    if not existed:
        now_ts = get_server_timestamp()
        for cat in VALID_CATEGORIES:
            conn.execute(
                "INSERT OR IGNORE INTO categories (name, description, parent_id, is_active, created_at) VALUES (?, ?, NULL, 1, ?)",
                (cat, "", now_ts),
            )


def get_category_names() -> list[str]:
    """Return ordered active category names from the categories table."""
    with get_db_connection() as conn:
        ensure_categories_table(conn)
        rows = conn.execute(
            "SELECT name FROM categories WHERE COALESCE(is_active, 1) = 1 ORDER BY name ASC, id ASC"
        ).fetchall()
        conn.commit()
    return [r["name"] for r in rows] if rows else list(VALID_CATEGORIES)


def fetch_categories_with_counts() -> list[sqlite3.Row]:
    """Fetch all categories along with parent category name, active status, and product count."""
    with get_db_connection() as conn:
        ensure_categories_table(conn)
        rows = conn.execute(
            """
            SELECT c.id, c.name, c.description, c.parent_id,
                   COALESCE(c.is_active, 1) AS is_active,
                   parent.name AS parent_name,
                   c.created_at,
                   COUNT(p.id) AS product_count
            FROM categories c
            LEFT JOIN categories parent ON parent.id = c.parent_id
            LEFT JOIN products p ON LOWER(TRIM(p.category)) = LOWER(TRIM(c.name))
            GROUP BY c.id
            ORDER BY c.name ASC, c.id ASC
            """
        ).fetchall()
        conn.commit()
    return rows


PURCHASE_UNITS = ("Bag", "Box", "Carton", "kg", "L", "PCS", "Packet", "Bottle")
PURCHASE_RETURN_REASONS = ("Damaged", "Defective", "Expired", "Wrong Item", "Excess Stock", "Other")


def ensure_purchases_schema(conn: sqlite3.Connection) -> None:
    """Create suppliers, purchases, purchase_returns, and supplier_ledger tables."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS suppliers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            phone TEXT,
            email TEXT,
            address TEXT,
            balance REAL NOT NULL DEFAULT 0,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        )
        """
    )
    supplier_cols = {
        row["name"]
        for row in conn.execute("PRAGMA table_info(suppliers)").fetchall()
    }
    if "is_active" not in supplier_cols:
        conn.execute("ALTER TABLE suppliers ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS purchases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            supplier_id INTEGER NOT NULL,
            invoice_no TEXT NOT NULL,
            purchase_date TEXT NOT NULL,
            payment_status TEXT NOT NULL,
            product_id INTEGER NOT NULL,
            product_name TEXT NOT NULL,
            batch_number TEXT NOT NULL,
            expiry_date TEXT NOT NULL,
            purchase_qty REAL NOT NULL,
            purchase_unit TEXT NOT NULL,
            conversion_factor REAL NOT NULL,
            added_stock REAL NOT NULL,
            selling_unit TEXT NOT NULL,
            purchase_unit_cost REAL NOT NULL,
            base_unit_cost REAL NOT NULL,
            total_amount REAL NOT NULL,
            paid_amount REAL NOT NULL,
            due_amount REAL NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY (supplier_id) REFERENCES suppliers(id) ON DELETE CASCADE,
            FOREIGN KEY (product_id) REFERENCES products(id) ON DELETE CASCADE
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS purchase_returns (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            purchase_id INTEGER,
            supplier_id INTEGER NOT NULL,
            product_id INTEGER NOT NULL,
            debit_note_no TEXT NOT NULL,
            return_date TEXT NOT NULL,
            quantity_returned REAL NOT NULL,
            unit_cost REAL NOT NULL,
            total_return_amount REAL NOT NULL,
            reason TEXT NOT NULL,
            notes TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY (purchase_id) REFERENCES purchases(id) ON DELETE SET NULL,
            FOREIGN KEY (supplier_id) REFERENCES suppliers(id) ON DELETE CASCADE,
            FOREIGN KEY (product_id) REFERENCES products(id) ON DELETE CASCADE
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS supplier_ledger (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            supplier_id INTEGER NOT NULL,
            entry_type TEXT NOT NULL,
            reference_no TEXT,
            debit_amount REAL NOT NULL DEFAULT 0,
            credit_amount REAL NOT NULL DEFAULT 0,
            balance_after REAL NOT NULL,
            description TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY (supplier_id) REFERENCES suppliers(id) ON DELETE CASCADE
        )
        """
    )


def fetch_all_suppliers(search_query: str = "", active_only: bool = False) -> list[sqlite3.Row]:
    """Fetch suppliers with purchase count and total volume."""
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        params: list[object] = []
        clauses: list[str] = []
        if active_only:
            clauses.append("COALESCE(s.is_active, 1) = 1")
        if search_query:
            escaped = search_query.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
            pattern = f"%{escaped}%"
            clauses.append("(LOWER(s.name) LIKE ? ESCAPE '\\' OR LOWER(COALESCE(s.phone, '')) LIKE ? ESCAPE '\\')")
            params.extend([pattern, pattern])
        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""

        return conn.execute(
            f"""
            SELECT s.id, s.name, s.phone, s.email, s.address, s.balance,
                   COALESCE(s.is_active, 1) AS is_active, s.created_at,
                   COUNT(DISTINCT p.id) AS purchase_count,
                   COALESCE(SUM(p.total_amount), 0) AS total_purchased
            FROM suppliers s
            LEFT JOIN purchases p ON p.supplier_id = s.id
            {where_sql}
            GROUP BY s.id
            ORDER BY s.name ASC, s.id ASC
            """,
            params,
        ).fetchall()


def ensure_customers_schema(conn: sqlite3.Connection) -> None:
    """Create customers table and add customer/payment columns to invoices if missing."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS customers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            phone TEXT,
            email TEXT,
            address TEXT,
            balance REAL NOT NULL DEFAULT 0,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        )
        """
    )
    customer_cols = {
        row["name"]
        for row in conn.execute("PRAGMA table_info(customers)").fetchall()
    }
    if "is_active" not in customer_cols:
        conn.execute("ALTER TABLE customers ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")
    invoice_cols = {
        row["name"]
        for row in conn.execute("PRAGMA table_info(invoices)").fetchall()
    }
    if "customer_id" not in invoice_cols:
        conn.execute("ALTER TABLE invoices ADD COLUMN customer_id INTEGER")
    if "paid_amount" not in invoice_cols:
        conn.execute("ALTER TABLE invoices ADD COLUMN paid_amount REAL NOT NULL DEFAULT 0")
    if "due_amount" not in invoice_cols:
        conn.execute("ALTER TABLE invoices ADD COLUMN due_amount REAL NOT NULL DEFAULT 0")
    if "discount_amount" not in invoice_cols:
        conn.execute("ALTER TABLE invoices ADD COLUMN discount_amount REAL NOT NULL DEFAULT 0")
    if "applied_promotions" not in invoice_cols:
        conn.execute("ALTER TABLE invoices ADD COLUMN applied_promotions TEXT")


def ensure_promotions_schema(conn: sqlite3.Connection) -> None:
    """Create the promotions table for quantity, bundle, and category discount rules."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS promotions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            promo_type TEXT NOT NULL,
            discount_type TEXT NOT NULL,
            discount_value REAL NOT NULL,
            min_qty REAL NOT NULL DEFAULT 1,
            target_product_name TEXT,
            bundle_products TEXT,
            target_category TEXT,
            qty_basis TEXT NOT NULL DEFAULT 'total_units',
            start_date TEXT NOT NULL,
            end_date TEXT NOT NULL,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        )
        """
    )
    promo_cols = {
        row["name"]
        for row in conn.execute("PRAGMA table_info(promotions)").fetchall()
    }
    if "qty_basis" not in promo_cols:
        conn.execute("ALTER TABLE promotions ADD COLUMN qty_basis TEXT NOT NULL DEFAULT 'total_units'")


def _serialize_promotion_row(row: sqlite3.Row) -> dict:
    """Convert a promotion DB row into a JSON-friendly dictionary."""
    bundle_list: list[str] = []
    raw_bundle = row["bundle_products"]
    if raw_bundle:
        try:
            parsed = json.loads(raw_bundle)
            if isinstance(parsed, list):
                bundle_list = [str(x).strip() for x in parsed if str(x).strip()]
        except (ValueError, TypeError):
            bundle_list = []
    return {
        "id": row["id"],
        "name": row["name"],
        "promo_type": row["promo_type"],
        "discount_type": row["discount_type"],
        "discount_value": float(row["discount_value"] or 0),
        "min_qty": float(row["min_qty"] or 1),
        "target_product_name": row["target_product_name"] or "",
        "bundle_products": bundle_list,
        "target_category": row["target_category"] or "",
        "qty_basis": (row["qty_basis"] if "qty_basis" in row.keys() and row["qty_basis"] else "total_units"),
        "start_date": row["start_date"],
        "end_date": row["end_date"],
        "is_active": int(row["is_active"] if row["is_active"] is not None else 1),
        "created_at": row["created_at"],
    }


def fetch_all_promotions() -> list[dict]:
    """Return all promotion rules ordered newest first."""
    with get_db_connection() as conn:
        ensure_promotions_schema(conn)
        rows = conn.execute("SELECT * FROM promotions ORDER BY id DESC").fetchall()
    return [_serialize_promotion_row(r) for r in rows]


def get_active_promotions_for_date(target_date: str) -> list[dict]:
    """Return active promotion rules whose date range covers target_date."""
    with get_db_connection() as conn:
        ensure_promotions_schema(conn)
        rows = conn.execute(
            """
            SELECT *
            FROM promotions
            WHERE is_active = 1
              AND start_date <= ?
              AND end_date >= ?
            ORDER BY id ASC
            """,
            (target_date, target_date),
        ).fetchall()
    return [_serialize_promotion_row(r) for r in rows]


def evaluate_promotions(
    cart_lines: list[dict],
    target_date: str,
    promotions_list: list[dict],
) -> tuple[float, list[dict]]:
    """Calculate total discount and list of applied promotions for cart lines."""
    subtotal = round(sum(float(line.get("line_total", 0) or 0) for line in cart_lines), 2)
    if subtotal <= 0 or not promotions_list:
        return 0.0, []

    applied: list[dict] = []
    for promo in promotions_list:
        if not promo.get("is_active"):
            continue
        if promo.get("start_date", "") > target_date or promo.get("end_date", "") < target_date:
            continue

        ptype = promo.get("promo_type")
        dtype = promo.get("discount_type")
        dval = float(promo.get("discount_value") or 0)
        if dval <= 0:
            continue

        base_amount = 0.0
        if ptype == "quantity":
            min_qty = float(promo.get("min_qty") or 1)
            target_prod = (promo.get("target_product_name") or "").strip().lower()
            if target_prod:
                matching = [
                    l for l in cart_lines
                    if (l.get("product_name") or "").strip().lower() == target_prod
                ]
                total_qty = sum(float(l.get("quantity", 0) or 0) for l in matching)
                if total_qty >= min_qty:
                    base_amount = sum(float(l.get("line_total", 0) or 0) for l in matching)
            else:
                qty_basis = promo.get("qty_basis") or "total_units"
                if qty_basis == "distinct_items":
                    distinct_count = len({
                        (l.get("product_name") or "").strip().lower()
                        for l in cart_lines
                        if float(l.get("quantity", 0) or 0) > 0 and (l.get("product_name") or "").strip()
                    })
                    if distinct_count >= min_qty:
                        base_amount = subtotal
                else:
                    total_cart_qty = sum(float(l.get("quantity", 0) or 0) for l in cart_lines)
                    if total_cart_qty >= min_qty:
                        base_amount = subtotal

        elif ptype == "bundle":
            req_names = [
                n.strip().lower() for n in (promo.get("bundle_products") or []) if n.strip()
            ]
            if req_names:
                cart_names = {
                    (l.get("product_name") or "").strip().lower()
                    for l in cart_lines
                    if float(l.get("quantity", 0) or 0) > 0
                }
                if all(req in cart_names for req in req_names):
                    req_set = set(req_names)
                    base_amount = sum(
                        float(l.get("line_total", 0) or 0)
                        for l in cart_lines
                        if (l.get("product_name") or "").strip().lower() in req_set
                    )

        elif ptype == "category":
            target_cat = (promo.get("target_category") or "").strip().lower()
            if target_cat:
                base_amount = sum(
                    float(l.get("line_total", 0) or 0)
                    for l in cart_lines
                    if (l.get("category") or "").strip().lower() == target_cat
                )

        if base_amount <= 0:
            continue

        if dtype == "percentage":
            disc = round(base_amount * min(dval, 100.0) / 100.0, 2)
        else:
            disc = round(min(dval, base_amount), 2)

        if disc > 0:
            applied.append(
                {
                    "id": promo["id"],
                    "name": promo["name"],
                    "promo_type": ptype,
                    "discount": disc,
                }
            )

    total_discount = round(min(subtotal, sum(a["discount"] for a in applied)), 2)
    return total_discount, applied


def fetch_all_customers(search_query: str = "", active_only: bool = False) -> list[sqlite3.Row]:
    """Fetch customers with order count and total purchase volume."""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        params: list[object] = []
        clauses: list[str] = []
        if active_only:
            clauses.append("COALESCE(c.is_active, 1) = 1")
        order_sql = "ORDER BY c.name ASC, c.id ASC"
        if search_query:
            escaped = search_query.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
            pattern = f"%{escaped}%"
            prefix_pattern = f"{escaped}%"
            clauses.append("(LOWER(c.name) LIKE ? ESCAPE '\\' OR LOWER(COALESCE(c.phone, '')) LIKE ? ESCAPE '\\')")
            params.extend([pattern, pattern])
            order_sql = (
                "ORDER BY CASE "
                "WHEN LOWER(c.name) LIKE ? ESCAPE '\\' OR LOWER(COALESCE(c.phone, '')) LIKE ? ESCAPE '\\' THEN 0 "
                "ELSE 1 END ASC, c.name ASC, c.id ASC"
            )
            params.extend([prefix_pattern, prefix_pattern])
        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""

        return conn.execute(
            f"""
            SELECT c.id, c.name, c.phone, c.email, c.address, c.balance,
                   COALESCE(c.is_active, 1) AS is_active, c.created_at,
                   COUNT(DISTINCT i.id) AS invoice_count,
                   COALESCE(SUM(i.total_amount), 0) AS total_spent
            FROM customers c
            LEFT JOIN invoices i ON i.customer_id = c.id
            {where_sql}
            GROUP BY c.id
            {order_sql}
            """,
            params,
        ).fetchall()


def ensure_stock_adjustments_table(conn: sqlite3.Connection) -> None:
    """Create the stock_adjustments audit table if it does not already exist."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS stock_adjustments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL,
            product_name TEXT NOT NULL,
            batch_number TEXT,
            adjustment_type TEXT NOT NULL,
            quantity_adjusted REAL NOT NULL,
            previous_stock REAL NOT NULL,
            new_stock REAL NOT NULL,
            reason TEXT NOT NULL,
            notes TEXT,
            adjusted_by TEXT NOT NULL,
            adjusted_at TEXT NOT NULL,
            FOREIGN KEY (product_id) REFERENCES products(id) ON DELETE CASCADE
        )
        """
    )


_last_expiry_check_date: str | None = None


def auto_write_off_expired_batches(target_date: str | None = None) -> list[dict]:
    """Deduct remaining stock for expired active batches and log them as 'Expired' in stock_adjustments."""
    today_str = target_date or get_today_date()
    now_ts = get_server_timestamp()
    processed: list[dict] = []

    with get_db_connection() as conn:
        ensure_stock_adjustments_table(conn)
        expired_batches = conn.execute(
            """
            SELECT id, product_name, batch_number, expiry_date, current_stock, unit
            FROM products
            WHERE is_active = 1
              AND current_stock > 0
              AND expiry_date IS NOT NULL
              AND TRIM(expiry_date) != ''
              AND DATE(expiry_date) < DATE(?)
            ORDER BY expiry_date ASC, id ASC
            """,
            (today_str,),
        ).fetchall()

        for b in expired_batches:
            prev_stock = float(b["current_stock"])
            conn.execute(
                """
                UPDATE products
                SET current_stock = 0,
                    is_active = 0,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
                """,
                (b["id"],),
            )
            conn.execute(
                """
                INSERT INTO stock_adjustments (
                    product_id, product_name, batch_number, adjustment_type,
                    quantity_adjusted, previous_stock, new_stock, reason, notes,
                    adjusted_by, adjusted_at
                )
                VALUES (?, ?, ?, 'deduct', ?, ?, 0, 'Expired', ?, 'system-expiry-job', ?)
                """,
                (
                    b["id"],
                    b["product_name"],
                    b["batch_number"],
                    prev_stock,
                    prev_stock,
                    f"Auto-expired batch write-off (expired on {b['expiry_date']})",
                    now_ts,
                ),
            )
            processed.append(
                {
                    "id": b["id"],
                    "product_name": b["product_name"],
                    "batch_number": b["batch_number"],
                    "expiry_date": b["expiry_date"],
                    "deducted_qty": prev_stock,
                    "unit": b["unit"],
                }
            )
        conn.commit()

    return processed


@app.before_request
def run_daily_expiry_check() -> None:
    """Automatically run the expired-batch write-off check once per calendar day."""
    global _last_expiry_check_date
    today_str = get_today_date()
    if _last_expiry_check_date == today_str:
        return

    with get_db_connection() as conn:
        conn.execute(
            "CREATE TABLE IF NOT EXISTS app_state (key TEXT PRIMARY KEY, value TEXT)"
        )
        row = conn.execute(
            "SELECT value FROM app_state WHERE key = 'last_expiry_check_date'"
        ).fetchone()
        if row is not None and row["value"] == today_str:
            _last_expiry_check_date = today_str
            return

    auto_write_off_expired_batches(target_date=today_str)

    with get_db_connection() as conn:
        conn.execute(
            "INSERT OR REPLACE INTO app_state (key, value) VALUES ('last_expiry_check_date', ?)",
            (today_str,),
        )
        conn.commit()
    _last_expiry_check_date = today_str


def fetch_recent_adjustments(
    start_date: str = "",
    end_date: str = "",
    product_query: str = "",
    reason: str = "",
    limit: int = 100,
) -> list[sqlite3.Row]:
    """Fetch stock adjustment audit log entries with optional date range, product, and reason filters."""
    clauses: list[str] = []
    params: list[object] = []

    if start_date:
        clauses.append("DATE(adjusted_at) >= ?")
        params.append(start_date)
    if end_date:
        clauses.append("DATE(adjusted_at) <= ?")
        params.append(end_date)
    if product_query:
        escaped = product_query.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
        pattern = f"%{escaped}%"
        clauses.append("(LOWER(product_name) LIKE ? ESCAPE '\\' OR LOWER(COALESCE(batch_number, '')) LIKE ? ESCAPE '\\')")
        params.extend([pattern, pattern])
    if reason:
        clauses.append("reason = ?")
        params.append(reason)

    where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
    params.append(limit)

    with get_db_connection() as conn:
        ensure_stock_adjustments_table(conn)
        return conn.execute(
            f"""
            SELECT id, product_id, product_name, batch_number, adjustment_type,
                   quantity_adjusted, previous_stock, new_stock, reason, notes,
                   adjusted_by, adjusted_at
            FROM stock_adjustments
            {where_sql}
            ORDER BY id DESC
            LIMIT ?
            """,
            params,
        ).fetchall()


def get_db_connection() -> sqlite3.Connection:
    """Create a SQLite connection with row access by column name."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def fetch_all_products(search_query: str = "") -> list[sqlite3.Row]:
    """Fetch products/batches ordered by name and expiry, optionally filtered by name, batch, or category."""
    with get_db_connection() as conn:
        if search_query:
            escaped = search_query.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
            pattern = f"%{escaped}%"
            return conn.execute(
                """
                SELECT id, product_name, batch_number, expiry_date, expiry_alert_days, category,
                       purchase_price, selling_price, current_stock, min_stock_threshold, unit, is_active
                FROM products
                WHERE LOWER(product_name) LIKE ? ESCAPE '\\'
                   OR LOWER(batch_number) LIKE ? ESCAPE '\\'
                   OR LOWER(category) LIKE ? ESCAPE '\\'
                ORDER BY product_name ASC, COALESCE(expiry_date, '9999-12-31') ASC, id ASC
                """,
                (pattern, pattern, pattern),
            ).fetchall()

        return conn.execute(
            """
            SELECT id, product_name, batch_number, expiry_date, expiry_alert_days, category,
                   purchase_price, selling_price, current_stock, min_stock_threshold, unit, is_active
            FROM products
            ORDER BY product_name ASC, COALESCE(expiry_date, '9999-12-31') ASC, id ASC
            """
        ).fetchall()


def fetch_product_by_id(product_id: int) -> sqlite3.Row | None:
    """Fetch a single product batch by id, or None if not found."""
    with get_db_connection() as conn:
        return conn.execute(
            """
            SELECT id, product_name, batch_number, expiry_date, expiry_alert_days, category,
                   purchase_price, selling_price, current_stock, min_stock_threshold, unit, is_active
            FROM products
            WHERE id = ?
            """,
            (product_id,),
        ).fetchone()


def parse_product_form(
    form,
    existing_category: str | None = None,
    existing_unit: str | None = None,
) -> tuple[tuple[str, str, str | None, int, str, float, float, float, float, str] | None, str | None]:
    """Validate and parse product/batch form fields, returning (values, error_message)."""
    product_name = form.get("product_name", "").strip()
    batch_number = form.get("batch_number", "").strip()
    expiry_date_raw = form.get("expiry_date", "").strip()
    category = form.get("category", "").strip()
    unit = form.get("unit", "").strip()
    raw_purchase = form.get("purchase_price", "").strip()
    raw_selling = form.get("selling_price", "").strip()
    raw_stock = form.get("current_stock", "").strip()

    if not product_name:
        return None, "Product name is required."
    if not batch_number:
        return None, "Batch number is required."
    if not raw_purchase:
        return None, "Purchase price is required."
    if not raw_selling:
        return None, "Selling price is required."
    if not raw_stock:
        return None, "Quantity is required."
    if not unit:
        return None, "Unit is required."

    try:
        purchase_price = float(raw_purchase)
        selling_price = float(raw_selling)
        current_stock = round(float(raw_stock), 4)
        raw_min = form.get("min_stock_threshold", "").strip()
        min_stock_threshold = round(
            float(raw_min) if raw_min != "" else float(DEFAULT_MIN_STOCK_THRESHOLD), 4
        )
        raw_exp_days = form.get("expiry_alert_days", "").strip()
        expiry_alert_days = (
            int(raw_exp_days) if raw_exp_days != "" else DEFAULT_EXPIRY_ALERT_DAYS
        )
    except ValueError:
        return None, "Please enter valid numeric values for prices, quantity, and thresholds."

    if not all(
        math.isfinite(v)
        for v in (purchase_price, selling_price, current_stock, min_stock_threshold)
    ):
        return None, "Please enter finite numeric values for prices, quantity, and min stock."

    expiry_date: str | None = None
    if expiry_date_raw:
        try:
            date.fromisoformat(expiry_date_raw)
        except ValueError:
            return None, "Please enter a valid expiry date (YYYY-MM-DD)."
        expiry_date = expiry_date_raw

    allowed_categories = set(get_category_names())
    if existing_category:
        allowed_categories.add(existing_category)
    if category not in allowed_categories:
        return None, "Please select a valid category."

    allowed_units = set(VALID_UNIT_VALUES)
    if existing_unit:
        allowed_units.add(existing_unit)
    if unit not in allowed_units:
        return None, "Please select a valid unit."

    if (
        purchase_price < 0
        or selling_price < 0
        or current_stock < 0
        or min_stock_threshold < 0
        or expiry_alert_days < 0
    ):
        return None, "Prices, quantity, and alert thresholds cannot be negative."

    if unit not in FRACTIONAL_UNITS and not float(current_stock).is_integer():
        return None, f"Quantity for {unit} must be a whole number."

    return (
        product_name,
        batch_number,
        expiry_date,
        expiry_alert_days,
        category,
        purchase_price,
        selling_price,
        current_stock,
        min_stock_threshold,
        unit,
    ), None


def fetch_recent_sales(limit: int = 10) -> list[sqlite3.Row]:
    """Fetch the most recent sales joined with product batch details."""
    with get_db_connection() as conn:
        return conn.execute(
            """
            SELECT s.id, s.invoice_id, p.product_name, p.batch_number, p.unit,
                   s.quantity_sold, s.unit_price, s.total_amount, s.sold_at
            FROM sales s
            JOIN products p ON p.id = s.product_id
            ORDER BY s.id DESC
            LIMIT ?
            """,
            (limit,),
        ).fetchall()


def get_today_date() -> str:
    """Return current local server date (YYYY-MM-DD)."""
    return datetime.now().date().isoformat()


def get_server_timestamp() -> str:
    """Return current local server timestamp (YYYY-MM-DD HH:MM:SS)."""
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def is_date_closed(target_date: str) -> bool:
    """Return True if target_date has already been finalized in daily_closings."""
    with get_db_connection() as conn:
        row = conn.execute(
            "SELECT 1 FROM daily_closings WHERE closing_date = ?",
            (target_date,),
        ).fetchone()
        return row is not None


def compute_day_summary(target_date: str) -> dict:
    """Compute sales and stock summary metrics for a given YYYY-MM-DD date."""
    with get_db_connection() as conn:
        tx_row = conn.execute(
            """
            SELECT COUNT(DISTINCT COALESCE(s.invoice_id, -s.id)) AS total_transactions,
                   COALESCE(SUM(s.quantity_sold), 0) AS total_units_sold,
                   COALESCE(SUM(s.total_amount), 0.0) AS total_revenue,
                   COALESCE(SUM(s.quantity_sold * p.purchase_price), 0.0) AS total_cogs
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE DATE(s.sold_at) = ?
            """,
            (target_date,),
        ).fetchone()

        ret_row = conn.execute(
            """
            SELECT COALESCE(SUM(r.quantity_returned), 0.0) AS returned_units,
                   COALESCE(SUM(r.total_return_amount), 0.0) AS return_amount,
                   COALESCE(SUM(r.quantity_returned * p.purchase_price), 0.0) AS reversed_cogs
            FROM returns r
            JOIN products p ON p.id = r.product_id
            WHERE DATE(r.returned_at) = ?
            """,
            (target_date,),
        ).fetchone()

        stock_row = conn.execute(
            """
            SELECT COALESCE(SUM(current_stock), 0) AS total_stock_units,
                   SUM(CASE WHEN current_stock < min_stock_threshold THEN 1 ELSE 0 END) AS low_stock_count
            FROM products
            """
        ).fetchone()

    total_revenue = round(tx_row["total_revenue"] - ret_row["return_amount"], 2)
    total_cogs = round(tx_row["total_cogs"] - ret_row["reversed_cogs"], 2)
    return {
        "closing_date": target_date,
        "total_transactions": tx_row["total_transactions"] or 0,
        "total_units_sold": round((tx_row["total_units_sold"] or 0) - (ret_row["returned_units"] or 0), 4),
        "total_revenue": total_revenue,
        "total_cogs": total_cogs,
        "net_profit": round(total_revenue - total_cogs, 2),
        "total_stock_units": stock_row["total_stock_units"] or 0,
        "low_stock_count": len(compute_stock_alerts(fetch_all_products())[0]),
    }


def get_session_state() -> tuple[str, bool]:
    """Return (active_session_date, is_closed), auto-opening on a new unclosed calendar date."""
    today_str = get_today_date()
    with get_db_connection() as conn:
        latest = conn.execute(
            "SELECT id, session_date, status FROM sales_sessions ORDER BY id DESC LIMIT 1"
        ).fetchone()

        if latest is not None and latest["status"] == "open":
            closed = conn.execute(
                "SELECT 1 FROM daily_closings WHERE closing_date = ?",
                (latest["session_date"],),
            ).fetchone()
            if closed is None and latest["session_date"] >= today_str:
                return latest["session_date"], False
            conn.execute(
                "UPDATE sales_sessions SET status = 'closed', closed_at = CURRENT_TIMESTAMP WHERE id = ?",
                (latest["id"],),
            )
            conn.commit()

        today_closed = conn.execute(
            "SELECT 1 FROM daily_closings WHERE closing_date = ?",
            (today_str,),
        ).fetchone()
        if today_closed is None:
            conn.execute(
                "INSERT INTO sales_sessions (session_date, status, started_by) VALUES (?, 'open', 'system')",
                (today_str,),
            )
            conn.commit()
            return today_str, False

    return today_str, True


def compute_expiry_alerts(products: list[sqlite3.Row]) -> tuple[list[dict], dict[int, dict]]:
    """Evaluate active sellable batches per product and aggregate expiry alerts across matching batches."""
    today_dt = date.fromisoformat(get_today_date())
    grouped_alerts: dict[str, dict] = {}
    status_by_id: dict[int, dict] = {}

    for p in products:
        if not p["expiry_date"]:
            continue
        try:
            exp_dt = date.fromisoformat(p["expiry_date"])
        except ValueError:
            continue
        days_remaining = (exp_dt - today_dt).days
        threshold = p["expiry_alert_days"]
        is_sellable = bool(p["is_active"]) and float(p["current_stock"]) > 0
        is_alert = is_sellable and (days_remaining < threshold)
        info = {
            "id": p["id"],
            "product_name": p["product_name"],
            "batch_number": p["batch_number"],
            "expiry_date": p["expiry_date"],
            "expiry_alert_days": threshold,
            "days_remaining": days_remaining,
            "is_expired": days_remaining < 0,
            "is_alert": is_alert,
        }
        status_by_id[p["id"]] = info
        if is_alert:
            key = p["product_name"].strip().lower()
            qty = float(p["current_stock"])
            if key not in grouped_alerts:
                grouped_alerts[key] = {
                    "id": p["id"],
                    "product_name": p["product_name"],
                    "unit": p["unit"],
                    "affected_qty": round(qty, 4),
                    "affected_batch_count": 1,
                    "batch_numbers": [p["batch_number"]] if p["batch_number"] else [],
                    "expiry_date": p["expiry_date"],
                    "expiry_alert_days": threshold,
                    "days_remaining": days_remaining,
                    "is_expired": days_remaining < 0,
                    "is_alert": True,
                }
            else:
                agg = grouped_alerts[key]
                agg["affected_qty"] = round(agg["affected_qty"] + qty, 4)
                agg["affected_batch_count"] += 1
                if p["batch_number"]:
                    agg["batch_numbers"].append(p["batch_number"])
                if days_remaining < agg["days_remaining"]:
                    agg["days_remaining"] = days_remaining
                    agg["expiry_date"] = p["expiry_date"]
                    agg["expiry_alert_days"] = threshold
                    agg["is_expired"] = days_remaining < 0

    expiring_products = []
    for agg in grouped_alerts.values():
        agg["batch_number"] = ", ".join(agg["batch_numbers"])
        expiring_products.append(agg)

    return expiring_products, status_by_id


def compute_stock_alerts(products: list[sqlite3.Row]) -> tuple[list[dict], list[dict], dict[str, dict]]:
    """Aggregate active sellable stock per product and flag only products below their minimum threshold."""
    grouped: dict[str, dict] = {}
    for p in products:
        key = p["product_name"].strip().lower()
        stock = float(p["current_stock"] or 0)
        is_active = bool(p["is_active"])
        sellable_qty = stock if (is_active and stock > 0) else 0.0
        if key not in grouped:
            grouped[key] = {
                "id": p["id"],
                "product_name": p["product_name"],
                "category": p["category"],
                "unit": p["unit"],
                "min_stock_threshold": float(p["min_stock_threshold"] or 0),
                "current_stock": 0.0,
                "active_batch_count": 0,
                "batch_numbers": [],
            }
        entry = grouped[key]
        if sellable_qty > 0:
            entry["current_stock"] = round(entry["current_stock"] + sellable_qty, 4)
            entry["active_batch_count"] += 1
            if entry["active_batch_count"] == 1:
                entry["id"] = p["id"]
            if p["batch_number"]:
                entry["batch_numbers"].append(p["batch_number"])
        # Use highest/explicit min_stock_threshold if master row has one
        thresh = float(p["min_stock_threshold"] or 0)
        if thresh > 0 and entry["min_stock_threshold"] == 0:
            entry["min_stock_threshold"] = thresh

    low_stock_products: list[dict] = []
    out_of_stock_products: list[dict] = []
    status_by_name: dict[str, dict] = {}

    for key, entry in grouped.items():
        total_stk = entry["current_stock"]
        min_thresh = entry["min_stock_threshold"]
        is_out = total_stk <= 0 and min_thresh > 0
        is_low = (not is_out) and (total_stk < min_thresh)
        entry["is_out_of_stock"] = is_out
        entry["is_low_stock"] = is_low
        entry["batch_number"] = ", ".join(entry["batch_numbers"]) if entry["batch_numbers"] else "—"
        status_by_name[key] = entry
        if is_out:
            out_of_stock_products.append(entry)
            low_stock_products.append(entry)
        elif is_low:
            low_stock_products.append(entry)

    return low_stock_products, out_of_stock_products, status_by_name


def render_index(search_query: str = "", error: str | None = None, status: int = 200):
    """Render the main inventory and sales dashboard."""
    all_products = fetch_all_products()
    products = fetch_all_products(search_query) if search_query else all_products
    low_stock_products, _, _ = compute_stock_alerts(all_products)
    expiring_products, expiry_status_by_id = compute_expiry_alerts(all_products)
    active_date, today_closed = get_session_state()
    customers_list = fetch_all_customers(active_only=True)
    master_products_map: dict[str, dict] = {}
    for p in all_products:
        if not (p["is_active"] and p["current_stock"] > 0):
            continue
        key = p["product_name"].strip().lower()
        if key not in master_products_map:
            master_products_map[key] = {
                "id": p["id"],
                "product_name": p["product_name"],
                "category": p["category"],
                "unit": p["unit"],
                "selling_price": float(p["selling_price"]),
                "current_stock": float(p["current_stock"]),
            }
        else:
            master_products_map[key]["current_stock"] = round(
                master_products_map[key]["current_stock"] + float(p["current_stock"]), 4
            )

    return (
        render_template(
            "index.html",
            products=products,
            all_products=all_products,
            all_products_json=list(master_products_map.values()),
            customers_json=[
                {
                    "id": c["id"],
                    "name": c["name"],
                    "phone": c["phone"] or "",
                    "balance": round(float(c["balance"] or 0), 2),
                }
                for c in customers_list
            ],
            sales=fetch_recent_sales(),
            low_stock_products=low_stock_products,
            expiring_products=expiring_products,
            expiry_status_by_id=expiry_status_by_id,
            default_min_stock=DEFAULT_MIN_STOCK_THRESHOLD,
            default_expiry_alert_days=DEFAULT_EXPIRY_ALERT_DAYS,
            today_closed=today_closed,
            today_date=active_date,
            active_promotions_json=get_active_promotions_for_date(active_date),
            categories=get_category_names(),
            units=VALID_UNITS,
            fractional_units=sorted(FRACTIONAL_UNITS),
            search_query=search_query,
            error=error,
        ),
        status,
    )


def login_required(view):
    """Redirect unauthenticated requests to the login page."""
    @wraps(view)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped


def admin_required(view):
    """Restrict access to users with the admin role."""
    @wraps(view)
    def wrapped(*args, **kwargs):
        if session.get("role") != "admin":
            return render_template("403.html"), 403
        return view(*args, **kwargs)
    return wrapped


@app.route("/login", methods=["GET", "POST"])
def login():
    """Authenticate a user and store their identity and role in the session."""
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        with get_db_connection() as conn:
            user = conn.execute(
                "SELECT id, username, password_hash, role FROM users WHERE username = ?",
                (username,),
            ).fetchone()

        if user is None or not check_password_hash(user["password_hash"], password):
            return render_template("login.html", error="Invalid username or password."), 401

        session.clear()
        session["user_id"] = user["id"]
        session["username"] = user["username"]
        session["role"] = user["role"]
        if user["role"] == "admin":
            return redirect(url_for("dashboard"))
        return redirect(url_for("index"))

    return render_template("login.html")


@app.route("/logout", methods=["GET", "POST"])
def logout():
    """Log out the current user and redirect to the login page."""
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    """Render the Admin dashboard or Cashier sales interface based on role."""
    search_query = request.args.get("q", "").strip() if session.get("role") == "admin" else ""
    return render_index(search_query=search_query)


def render_products(search_query: str = "", error: str | None = None, status: int = 200):
    """Render the product inventory management view grouped into one master row per product."""
    all_products = fetch_all_products()
    filtered_batches = fetch_all_products(search_query) if search_query else all_products
    low_stock_products, _, _ = compute_stock_alerts(all_products)
    expiring_products, expiry_status_by_id = compute_expiry_alerts(all_products)

    grouped_map: dict[str, dict] = {}
    for b in filtered_batches:
        key = b["product_name"].strip().lower()
        exp = expiry_status_by_id.get(b["id"])
        is_exp_alert = bool(exp and exp["is_alert"])
        if key not in grouped_map:
            grouped_map[key] = {
                "representative_id": b["id"],
                "product_name": b["product_name"],
                "category": b["category"],
                "unit": b["unit"],
                "min_stock_threshold": float(b["min_stock_threshold"]),
                "selling_price": float(b["selling_price"]),
                "total_stock": 0.0,
                "total_cost_value": 0.0,
                "fallback_purchase_price": float(b["purchase_price"]),
                "batch_count": 0,
                "is_active": False,
                "has_expiry_alert": False,
                "batch_numbers": [],
            }
        entry = grouped_map[key]
        stock = float(b["current_stock"])
        is_master_placeholder = (
            (b["batch_number"] or "").startswith("SKU-")
            and float(b["purchase_price"]) == 0
            and float(b["selling_price"]) == 0
            and stock == 0
        )
        entry["total_stock"] = round(entry["total_stock"] + stock, 4)
        entry["total_cost_value"] += stock * float(b["purchase_price"])
        if not is_master_placeholder:
            entry["batch_count"] += 1
            if b["batch_number"]:
                entry["batch_numbers"].append(b["batch_number"])
        if float(b["selling_price"]) > 0:
            entry["selling_price"] = float(b["selling_price"])
        entry["is_active"] = entry["is_active"] or bool(b["is_active"])
        entry["has_expiry_alert"] = entry["has_expiry_alert"] or is_exp_alert

    grouped_products: list[dict] = []
    for entry in grouped_map.values():
        total_stk = entry["total_stock"]
        avg_cost = (
            round(entry["total_cost_value"] / total_stk, 2)
            if total_stk > 0
            else round(entry["fallback_purchase_price"], 2)
        )
        entry["avg_purchase_price"] = avg_cost
        entry["search_blob"] = " ".join(
            [entry["product_name"], entry["category"], *entry["batch_numbers"]]
        ).lower()
        grouped_products.append(entry)

    return (
        render_template(
            "products.html",
            products=grouped_products,
            low_stock_products=low_stock_products,
            expiring_products=expiring_products,
            expiry_status_by_id=expiry_status_by_id,
            search_query=search_query,
            error=error,
        ),
        status,
    )


def build_category_tree(categories_rows: list[sqlite3.Row]) -> list[dict]:
    """Organize flat category rows into a hierarchical tree of parents and nested sub-categories."""
    nodes_by_id: dict[int, dict] = {}
    for r in categories_rows:
        nodes_by_id[r["id"]] = {**dict(r), "children": []}

    roots: list[dict] = []
    for node in nodes_by_id.values():
        pid = node.get("parent_id")
        if pid is not None and pid in nodes_by_id and pid != node["id"]:
            nodes_by_id[pid]["children"].append(node)
        else:
            roots.append(node)

    def _flatten_descendants(node: dict, depth: int = 1) -> list[dict]:
        out: list[dict] = []
        for child in node["children"]:
            child_copy = {**child, "depth": depth}
            out.append(child_copy)
            out.extend(_flatten_descendants(child, depth + 1))
        return out

    for root in roots:
        root["descendants"] = _flatten_descendants(root, 1)

    return roots


def get_active_category_tree() -> list[dict]:
    """Return active categories organized into a hierarchical tree for product selectors."""
    with get_db_connection() as conn:
        ensure_categories_table(conn)
        rows = conn.execute(
            "SELECT * FROM categories WHERE is_active = 1 ORDER BY name COLLATE NOCASE"
        ).fetchall()
    return build_category_tree(rows)


def _render_categories_page(
    form_data=None,
    error: str | None = None,
    success: str | None = None,
    status: int = 200,
):
    """Render the Categories page with both flat list (for dropdowns) and hierarchical tree."""
    cats = fetch_categories_with_counts()
    return (
        render_template(
            "categories.html",
            categories=cats,
            category_tree=build_category_tree(cats),
            form_data=form_data or {},
            error=error,
            success=success,
        ),
        status,
    )


@app.route("/categories", methods=["GET", "POST"])
@login_required
@admin_required
def categories():
    """Render the Categories page and handle creating new categories or sub-categories."""
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        description = request.form.get("description", "").strip()
        parent_id_raw = request.form.get("parent_id", "").strip()
        is_active = 1 if request.form.get("is_active") == "1" else 0

        if not name:
            return _render_categories_page(
                form_data=request.form,
                error="Category name is required.",
                status=400,
            )

        parent_id: int | None = None
        if parent_id_raw:
            try:
                parent_id = int(parent_id_raw)
            except ValueError:
                return _render_categories_page(
                    form_data=request.form,
                    error="Invalid parent category selected.",
                    status=400,
                )

        with get_db_connection() as conn:
            ensure_categories_table(conn)
            dup = conn.execute(
                "SELECT 1 FROM categories WHERE LOWER(TRIM(name)) = LOWER(TRIM(?)) LIMIT 1",
                (name,),
            ).fetchone()
            if dup is not None:
                return _render_categories_page(
                    form_data=request.form,
                    error=f"Category '{name}' already exists.",
                    status=400,
                )

            if parent_id is not None:
                p_exists = conn.execute("SELECT 1 FROM categories WHERE id = ?", (parent_id,)).fetchone()
                if p_exists is None:
                    return _render_categories_page(
                        form_data=request.form,
                        error="Selected parent category was not found.",
                        status=400,
                    )

            conn.execute(
                "INSERT INTO categories (name, description, parent_id, is_active, created_at) VALUES (?, ?, ?, ?, ?)",
                (name, description or None, parent_id, is_active, get_server_timestamp()),
            )
            conn.commit()

        return redirect(url_for("categories", success=f"Category '{name}' created."))

    return _render_categories_page(
        error=request.args.get("error"),
        success=request.args.get("success"),
    )


@app.route("/categories/<int:category_id>/edit", methods=["POST"])
@login_required
@admin_required
def edit_category(category_id: int):
    """Update a category's name, description, parent_id, and active status."""
    name = request.form.get("name", "").strip()
    description = request.form.get("description", "").strip()
    parent_id_raw = request.form.get("parent_id", "").strip()
    is_active = 1 if request.form.get("is_active") == "1" else 0
    if not name:
        return redirect(url_for("categories", error="Category name cannot be empty."))

    parent_id: int | None = None
    if parent_id_raw:
        try:
            parent_id = int(parent_id_raw)
        except ValueError:
            return redirect(url_for("categories", error="Invalid parent category."))
        if parent_id == category_id:
            return redirect(url_for("categories", error="A category cannot be its own parent."))

    with get_db_connection() as conn:
        ensure_categories_table(conn)
        cat = conn.execute("SELECT id, name FROM categories WHERE id = ?", (category_id,)).fetchone()
        if cat is None:
            abort(404)

        dup = conn.execute(
            "SELECT 1 FROM categories WHERE LOWER(TRIM(name)) = LOWER(TRIM(?)) AND id != ? LIMIT 1",
            (name, category_id),
        ).fetchone()
        if dup is not None:
            return redirect(url_for("categories", error=f"Category '{name}' already exists."))

        old_name = cat["name"]
        conn.execute(
            "UPDATE categories SET name = ?, description = ?, parent_id = ?, is_active = ? WHERE id = ?",
            (name, description or None, parent_id, is_active, category_id),
        )
        if old_name != name:
            conn.execute(
                "UPDATE products SET category = ?, updated_at = CURRENT_TIMESTAMP WHERE LOWER(TRIM(category)) = LOWER(TRIM(?))",
                (name, old_name),
            )
        conn.commit()

    return redirect(url_for("categories", success=f"Category '{name}' updated."))


@app.route("/categories/<int:category_id>/toggle-active", methods=["POST"])
@login_required
@admin_required
def toggle_category_active(category_id: int):
    """Toggle a category's active/inactive status."""
    with get_db_connection() as conn:
        ensure_categories_table(conn)
        cat = conn.execute(
            "SELECT id, name, COALESCE(is_active, 1) AS is_active FROM categories WHERE id = ?",
            (category_id,),
        ).fetchone()
        if cat is None:
            abort(404)
        new_status = 0 if cat["is_active"] else 1
        conn.execute("UPDATE categories SET is_active = ? WHERE id = ?", (new_status, category_id))
        conn.commit()
    label = "activated" if new_status else "deactivated"
    return redirect(url_for("categories", success=f"Category '{cat['name']}' {label}."))


@app.route("/categories/<int:category_id>/delete", methods=["POST"])
@login_required
@admin_required
def delete_category(category_id: int):
    """Delete a category if no products are assigned to it."""
    with get_db_connection() as conn:
        ensure_categories_table(conn)
        cat = conn.execute("SELECT id, name FROM categories WHERE id = ?", (category_id,)).fetchone()
        if cat is None:
            abort(404)

        count = conn.execute(
            "SELECT COUNT(*) FROM products WHERE LOWER(TRIM(category)) = LOWER(TRIM(?))",
            (cat["name"],),
        ).fetchone()[0]
        if count > 0:
            return redirect(
                url_for(
                    "categories",
                    error=f"Cannot delete '{cat['name']}' because {count} product(s) belong to it.",
                )
            )

        conn.execute("DELETE FROM categories WHERE id = ?", (category_id,))
        conn.commit()

    return redirect(url_for("categories", success=f"Category '{cat['name']}' deleted."))


def _render_purchases_page(
    error: str | None = None,
    success: str | None = None,
    form_data=None,
    status: int = 200,
):
    """Render the Purchases, Batch Entry, and Purchase Returns / Debit Note page."""
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        purchases_rows = conn.execute(
            """
            SELECT p.*, s.name AS supplier_name
            FROM purchases p
            JOIN suppliers s ON s.id = p.supplier_id
            ORDER BY p.id DESC
            LIMIT 50
            """
        ).fetchall()
        returns_rows = conn.execute(
            """
            SELECT r.*, s.name AS supplier_name, pr.product_name, pr.batch_number, pr.unit
            FROM purchase_returns r
            JOIN suppliers s ON s.id = r.supplier_id
            JOIN products pr ON pr.id = r.product_id
            ORDER BY r.id DESC
            LIMIT 50
            """
        ).fetchall()

        batch_supplier_rows = conn.execute(
            """
            SELECT p.id AS purchase_id, p.invoice_no, p.product_id, p.batch_number,
                   p.supplier_id, s.name AS supplier_name,
                   pr.product_name, pr.current_stock, pr.unit, pr.purchase_price
            FROM purchases p
            JOIN suppliers s ON s.id = p.supplier_id
            JOIN products pr ON pr.id = p.product_id
            ORDER BY p.id DESC
            """
        ).fetchall()

    batch_supplier_by_pid: dict[str, dict] = {}
    batch_supplier_by_batch: dict[str, dict] = {}
    batches_by_supplier: dict[str, list[dict]] = {}
    seen_pid_per_sup: dict[str, set[int]] = {}
    for row in batch_supplier_rows:
        info = {
            "purchase_id": row["purchase_id"],
            "invoice_no": row["invoice_no"],
            "product_id": row["product_id"],
            "product_name": row["product_name"],
            "batch_number": row["batch_number"],
            "current_stock": float(row["current_stock"] or 0),
            "unit": row["unit"],
            "purchase_price": float(row["purchase_price"] or 0),
            "supplier_id": row["supplier_id"],
            "supplier_name": row["supplier_name"],
        }
        pid_key = str(row["product_id"])
        if pid_key not in batch_supplier_by_pid:
            batch_supplier_by_pid[pid_key] = info
        b_key = (row["batch_number"] or "").strip().lower()
        if b_key and b_key not in batch_supplier_by_batch:
            batch_supplier_by_batch[b_key] = info
        sup_key = str(row["supplier_id"])
        if sup_key not in seen_pid_per_sup:
            seen_pid_per_sup[sup_key] = set()
            batches_by_supplier[sup_key] = []
        if row["product_id"] not in seen_pid_per_sup[sup_key] and not (row["batch_number"] or "").startswith("SKU-"):
            seen_pid_per_sup[sup_key].add(row["product_id"])
            batches_by_supplier[sup_key].append(info)

    all_products = fetch_all_products()
    return (
        render_template(
            "purchases.html",
            suppliers=fetch_all_suppliers(active_only=True),
            products=all_products,
            products_json=[dict(p) for p in all_products],
            batch_supplier_by_pid=batch_supplier_by_pid,
            batch_supplier_by_batch=batch_supplier_by_batch,
            batches_by_supplier=batches_by_supplier,
            categories=get_category_names(),
            category_tree=get_active_category_tree(),
            purchase_units=PURCHASE_UNITS,
            selling_units=VALID_UNITS,
            return_reasons=PURCHASE_RETURN_REASONS,
            purchases=purchases_rows,
            returns=returns_rows,
            today_date=get_today_date(),
            default_min_stock=DEFAULT_MIN_STOCK_THRESHOLD,
            default_expiry_alert_days=DEFAULT_EXPIRY_ALERT_DAYS,
            form_data=form_data or {},
            error=error,
            success=success,
        ),
        status,
    )


@app.route("/purchases/history")
@login_required
@admin_required
def purchase_history():
    """Display all recorded supplier purchases with filtering by invoice, supplier, or batch."""
    search_query = request.args.get("q", "").strip()
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        params: list[object] = []
        where_sql = ""
        if search_query:
            escaped = search_query.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
            pattern = f"%{escaped}%"
            where_sql = """
                WHERE LOWER(p.invoice_no) LIKE ? ESCAPE '\\'
                   OR LOWER(s.name) LIKE ? ESCAPE '\\'
                   OR LOWER(p.product_name) LIKE ? ESCAPE '\\'
                   OR LOWER(p.batch_number) LIKE ? ESCAPE '\\'
            """
            params.extend([pattern, pattern, pattern, pattern])

        rows = conn.execute(
            f"""
            SELECT p.*, s.name AS supplier_name, s.phone AS supplier_phone, s.balance AS supplier_balance
            FROM purchases p
            JOIN suppliers s ON s.id = p.supplier_id
            {where_sql}
            ORDER BY s.name ASC, p.purchase_date DESC, p.id DESC
            """,
            params,
        ).fetchall()

    supplier_map: dict[int, dict] = {}
    for r in rows:
        sid = r["supplier_id"]
        if sid not in supplier_map:
            supplier_map[sid] = {
                "supplier_id": sid,
                "supplier_name": r["supplier_name"],
                "supplier_phone": r["supplier_phone"] or "",
                "supplier_balance": round(float(r["supplier_balance"] or 0), 2),
                "purchase_count": 0,
                "total_amount": 0.0,
                "total_paid": 0.0,
                "total_due": 0.0,
                "purchases": [],
            }
        grp = supplier_map[sid]
        amt = float(r["total_amount"] or 0)
        paid = float(r["paid_amount"] or 0)
        due = float(r["due_amount"] or 0)
        grp["purchase_count"] += 1
        grp["total_amount"] = round(grp["total_amount"] + amt, 2)
        grp["total_paid"] = round(grp["total_paid"] + paid, 2)
        grp["total_due"] = round(grp["total_due"] + due, 2)
        grp["purchases"].append(r)

    supplier_groups = list(supplier_map.values())
    total_amount_sum = round(sum(float(r["total_amount"] or 0) for r in rows), 2)
    total_paid_sum = round(sum(float(r["paid_amount"] or 0) for r in rows), 2)
    total_due_sum = round(sum(float(r["due_amount"] or 0) for r in rows), 2)

    return render_template(
        "purchase_history.html",
        purchases=rows,
        supplier_groups=supplier_groups,
        search_query=search_query,
        total_amount_sum=total_amount_sum,
        total_paid_sum=total_paid_sum,
        total_due_sum=total_due_sum,
        error=request.args.get("error"),
        success=request.args.get("success"),
    )


@app.route("/purchases/invoice/<int:purchase_id>")
@login_required
@admin_required
def purchase_invoice(purchase_id: int):
    """Render or download a full purchase invoice document (including multi-item lines)."""
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        purchase = conn.execute(
            """
            SELECT p.*, s.name AS supplier_name, s.phone AS supplier_phone,
                   s.email AS supplier_email, s.address AS supplier_address,
                   s.balance AS supplier_balance
            FROM purchases p
            JOIN suppliers s ON s.id = p.supplier_id
            WHERE p.id = ?
            """,
            (purchase_id,),
        ).fetchone()
        if purchase is None:
            abort(404)

        invoice_items = conn.execute(
            """
            SELECT *
            FROM purchases
            WHERE supplier_id = ? AND invoice_no = ?
            ORDER BY id ASC
            """,
            (purchase["supplier_id"], purchase["invoice_no"]),
        ).fetchall()

    if not invoice_items:
        invoice_items = [purchase]

    invoice_total = round(sum(float(it["total_amount"] or 0) for it in invoice_items), 2)
    invoice_paid = round(sum(float(it["paid_amount"] or 0) for it in invoice_items), 2)
    invoice_due = round(sum(float(it["due_amount"] or 0) for it in invoice_items), 2)
    if invoice_due <= 0.005:
        invoice_status = "Paid"
    elif invoice_paid > 0.005:
        invoice_status = "Partial"
    else:
        invoice_status = "Due"

    if request.args.get("download", "").lower() == "csv":
        buf = io.StringIO()
        writer = csv.writer(buf)
        writer.writerow([
            "Invoice No", "Purchase Date", "Supplier", "Product", "Batch",
            "Expiry Date", "Purchase Qty", "Purchase Unit", "Conversion Factor",
            "Added Stock", "Selling Unit", "Unit Cost", "Total Amount",
            "Paid Amount", "Due Amount", "Payment Status",
        ])
        for it in invoice_items:
            writer.writerow([
                it["invoice_no"], it["purchase_date"], purchase["supplier_name"],
                it["product_name"], it["batch_number"], it["expiry_date"],
                it["purchase_qty"], it["purchase_unit"], it["conversion_factor"],
                it["added_stock"], it["selling_unit"], it["purchase_unit_cost"],
                it["total_amount"], it["paid_amount"], it["due_amount"],
                it["payment_status"],
            ])
        return Response(
            buf.getvalue(),
            mimetype="text/csv",
            headers={"Content-Disposition": f"attachment; filename=purchase_invoice_{purchase['invoice_no']}.csv"},
        )

    return render_template(
        "purchase_invoice.html",
        purchase=purchase,
        invoice_items=invoice_items,
        invoice_total=invoice_total,
        invoice_paid=invoice_paid,
        invoice_due=invoice_due,
        invoice_status=invoice_status,
    )


@app.route("/purchases", methods=["GET", "POST"])
@login_required
@admin_required
def purchases():
    """Handle single or multi-item purchase entry with unit conversion, weighted average cost, and supplier ledger sync."""
    if request.method == "GET":
        prefill: dict = {}
        pid_raw = request.args.get("product_id", "").strip()
        if pid_raw.isdigit():
            prod = fetch_product_by_id(int(pid_raw))
            if prod is not None:
                prefill = {
                    "product_name": prod["product_name"],
                    "category": prod["category"],
                    "selling_unit": prod["unit"],
                }
                if float(prod["selling_price"] or 0) > 0:
                    prefill["selling_price"] = f"{float(prod['selling_price']):.2f}"
        return _render_purchases_page(
            error=request.args.get("error"),
            success=request.args.get("success"),
            form_data=prefill,
        )

    supplier_id_raw = request.form.get("supplier_id", "").strip()
    invoice_no = request.form.get("invoice_no", "").strip()
    purchase_date = request.form.get("purchase_date", "").strip() or get_today_date()
    payment_status = request.form.get("payment_status", "").strip()

    # Collect multi-item arrays (falling back to single-item field names for backward compatibility)
    names = request.form.getlist("product_name[]")
    if names:
        categories_list = request.form.getlist("category[]")
        batches = request.form.getlist("batch_number[]")
        expiries = request.form.getlist("expiry_date[]")
        qtys = request.form.getlist("purchase_qty[]")
        p_units = request.form.getlist("purchase_unit[]")
        conversions = request.form.getlist("conversion_factor[]")
        s_units = request.form.getlist("selling_unit[]")
        costs = request.form.getlist("purchase_unit_cost[]")
        s_prices = request.form.getlist("selling_price[]")
    else:
        names = [request.form.get("product_name", "")]
        categories_list = [request.form.get("category", "")]
        batches = [request.form.get("batch_number", "")]
        expiries = [request.form.get("expiry_date", "")]
        qtys = [request.form.get("purchase_qty", "")]
        p_units = [request.form.get("purchase_unit", "")]
        conversions = [request.form.get("conversion_factor", "1")]
        s_units = [request.form.get("selling_unit", "")]
        costs = [request.form.get("purchase_unit_cost", "")]
        s_prices = [request.form.get("selling_price", "")]

    def _build_error_form_data() -> dict:
        items_data = []
        for idx in range(len(names)):
            items_data.append(
                {
                    "product_name": names[idx].strip() if idx < len(names) else "",
                    "category": categories_list[idx].strip() if idx < len(categories_list) else "",
                    "batch_number": batches[idx].strip() if idx < len(batches) else "",
                    "expiry_date": expiries[idx].strip() if idx < len(expiries) else "",
                    "purchase_qty": qtys[idx].strip() if idx < len(qtys) else "",
                    "purchase_unit": p_units[idx].strip() if idx < len(p_units) else "Bag",
                    "conversion_factor": conversions[idx].strip() if idx < len(conversions) else "1",
                    "selling_unit": s_units[idx].strip() if idx < len(s_units) else "",
                    "purchase_unit_cost": costs[idx].strip() if idx < len(costs) else "",
                    "selling_price": s_prices[idx].strip() if idx < len(s_prices) else "",
                }
            )
        return {
            "supplier_id": supplier_id_raw,
            "invoice_no": invoice_no,
            "purchase_date": purchase_date,
            "payment_status": payment_status or "Due",
            "items": items_data,
        }

    try:
        supplier_id = int(supplier_id_raw)
    except ValueError:
        return _render_purchases_page(error="Please select a valid supplier.", form_data=_build_error_form_data(), status=400)

    if not invoice_no:
        return _render_purchases_page(error="Invoice No. is required.", form_data=_build_error_form_data(), status=400)
    if payment_status not in {"Paid", "Due"}:
        return _render_purchases_page(error="Payment Status must be Paid or Due.", form_data=_build_error_form_data(), status=400)
    try:
        date.fromisoformat(purchase_date)
    except ValueError:
        return _render_purchases_page(error="Please enter a valid purchase date (YYYY-MM-DD).", form_data=_build_error_form_data(), status=400)

    if not names:
        return _render_purchases_page(error="At least one purchase item is required.", form_data=_build_error_form_data(), status=400)

    valid_categories = set(get_category_names())
    parsed_items: list[dict] = []
    for idx in range(len(names)):
        row_num = idx + 1
        p_name = names[idx].strip()
        cat = categories_list[idx].strip() if idx < len(categories_list) else ""
        b_num = batches[idx].strip() if idx < len(batches) else ""
        exp_date = expiries[idx].strip() if idx < len(expiries) else ""
        qty_raw = qtys[idx].strip() if idx < len(qtys) else ""
        p_unit = p_units[idx].strip() if idx < len(p_units) else ""
        conv_raw = conversions[idx].strip() if idx < len(conversions) else ""
        s_unit = s_units[idx].strip() if idx < len(s_units) else ""
        cost_raw = costs[idx].strip() if idx < len(costs) else ""
        s_price_raw = s_prices[idx].strip() if idx < len(s_prices) else ""

        if not p_name or not b_num or not exp_date:
            return _render_purchases_page(
                error=f"Item #{row_num}: Product Name, Batch Number, and Expiry Date are mandatory.",
                form_data=_build_error_form_data(),
                status=400,
            )
        try:
            date.fromisoformat(exp_date)
        except ValueError:
            return _render_purchases_page(
                error=f"Item #{row_num}: Please enter a valid expiry date (YYYY-MM-DD).",
                form_data=_build_error_form_data(),
                status=400,
            )
        if cat not in valid_categories:
            return _render_purchases_page(
                error=f"Item #{row_num}: Please select a valid category.",
                form_data=_build_error_form_data(),
                status=400,
            )
        if s_unit not in set(VALID_UNIT_VALUES):
            return _render_purchases_page(
                error=f"Item #{row_num}: Please select a valid selling unit.",
                form_data=_build_error_form_data(),
                status=400,
            )
        if not p_unit:
            p_unit = s_unit

        try:
            purchase_qty = float(qty_raw)
            conversion_factor = float(conv_raw)
            purchase_unit_cost = float(cost_raw)
            selling_price = float(s_price_raw)
            if (
                not math.isfinite(purchase_qty)
                or not math.isfinite(conversion_factor)
                or not math.isfinite(purchase_unit_cost)
                or not math.isfinite(selling_price)
                or purchase_qty <= 0
                or conversion_factor <= 0
                or purchase_unit_cost < 0
                or selling_price < 0
            ):
                raise ValueError
        except ValueError:
            return _render_purchases_page(
                error=f"Item #{row_num}: Quantity, conversion factor, cost, and selling price must be valid positive numbers.",
                form_data=_build_error_form_data(),
                status=400,
            )

        added_stock = round(purchase_qty * conversion_factor, 4)
        base_unit_cost = round(purchase_unit_cost / conversion_factor, 4)
        line_total = round(purchase_qty * purchase_unit_cost, 2)
        line_paid = line_total if payment_status == "Paid" else 0.0
        line_due = round(line_total - line_paid, 2)
        parsed_items.append(
            {
                "product_name": p_name,
                "category": cat,
                "batch_number": b_num,
                "expiry_date": exp_date,
                "purchase_qty": purchase_qty,
                "purchase_unit": p_unit,
                "conversion_factor": conversion_factor,
                "added_stock": added_stock,
                "selling_unit": s_unit,
                "purchase_unit_cost": purchase_unit_cost,
                "base_unit_cost": base_unit_cost,
                "total_amount": line_total,
                "paid_amount": line_paid,
                "due_amount": line_due,
                "selling_price": selling_price,
            }
        )

    now_ts = get_server_timestamp()
    invoice_total = round(sum(it["total_amount"] for it in parsed_items), 2)
    invoice_paid = round(sum(it["paid_amount"] for it in parsed_items), 2)

    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        supplier = conn.execute("SELECT id, name, balance FROM suppliers WHERE id = ?", (supplier_id,)).fetchone()
        if supplier is None:
            return _render_purchases_page(error="Selected supplier was not found.", form_data=_build_error_form_data(), status=404)

        for it in parsed_items:
            existing = conn.execute(
                "SELECT id, product_name, purchase_price, current_stock FROM products WHERE LOWER(batch_number) = LOWER(?)",
                (it["batch_number"],),
            ).fetchone()

            if existing is not None:
                product_id = existing["id"]
                old_stock = float(existing["current_stock"])
                old_cost = float(existing["purchase_price"])
                new_stock = round(old_stock + it["added_stock"], 4)
                weighted_avg_cost = (
                    round(((old_stock * old_cost) + (it["added_stock"] * it["base_unit_cost"])) / new_stock, 4)
                    if new_stock > 0
                    else it["base_unit_cost"]
                )
                conn.execute(
                    """
                    UPDATE products
                    SET current_stock = ?,
                        purchase_price = ?,
                        selling_price = ?,
                        expiry_date = ?,
                        is_active = 1,
                        updated_at = CURRENT_TIMESTAMP
                    WHERE id = ?
                    """,
                    (new_stock, weighted_avg_cost, it["selling_price"], it["expiry_date"], product_id),
                )
            else:
                cur = conn.execute(
                    """
                    INSERT INTO products (
                        product_name, batch_number, expiry_date, expiry_alert_days, category,
                        purchase_price, selling_price, current_stock, min_stock_threshold, unit, is_active
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
                    """,
                    (
                        it["product_name"],
                        it["batch_number"],
                        it["expiry_date"],
                        DEFAULT_EXPIRY_ALERT_DAYS,
                        it["category"],
                        it["base_unit_cost"],
                        it["selling_price"],
                        it["added_stock"],
                        DEFAULT_MIN_STOCK_THRESHOLD,
                        it["selling_unit"],
                    ),
                )
                product_id = cur.lastrowid

            conn.execute(
                """
                INSERT INTO purchases (
                    supplier_id, invoice_no, purchase_date, payment_status,
                    product_id, product_name, batch_number, expiry_date,
                    purchase_qty, purchase_unit, conversion_factor, added_stock, selling_unit,
                    purchase_unit_cost, base_unit_cost, total_amount, paid_amount, due_amount, created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    supplier_id,
                    invoice_no,
                    purchase_date,
                    payment_status,
                    product_id,
                    it["product_name"],
                    it["batch_number"],
                    it["expiry_date"],
                    it["purchase_qty"],
                    it["purchase_unit"],
                    it["conversion_factor"],
                    it["added_stock"],
                    it["selling_unit"],
                    it["purchase_unit_cost"],
                    it["base_unit_cost"],
                    it["total_amount"],
                    it["paid_amount"],
                    it["due_amount"],
                    now_ts,
                ),
            )

        # Sync consolidated invoice to supplier ledger
        curr_balance = float(supplier["balance"] or 0)
        balance_after_purchase = round(curr_balance + invoice_total, 2)
        item_summary = ", ".join(f"{it['product_name']} [{it['batch_number']}]" for it in parsed_items[:4])
        if len(parsed_items) > 4:
            item_summary += f" (+{len(parsed_items) - 4} more)"
        conn.execute(
            """
            INSERT INTO supplier_ledger (
                supplier_id, entry_type, reference_no, debit_amount, credit_amount, balance_after, description, created_at
            )
            VALUES (?, 'Purchase', ?, 0, ?, ?, ?, ?)
            """,
            (
                supplier_id,
                invoice_no,
                invoice_total,
                balance_after_purchase,
                f"Purchase ({len(parsed_items)} item(s)): {item_summary}",
                now_ts,
            ),
        )
        final_balance = balance_after_purchase
        if invoice_paid > 0:
            final_balance = round(balance_after_purchase - invoice_paid, 2)
            conn.execute(
                """
                INSERT INTO supplier_ledger (
                    supplier_id, entry_type, reference_no, debit_amount, credit_amount, balance_after, description, created_at
                )
                VALUES (?, 'Payment', ?, ?, 0, ?, ?, ?)
                """,
                (
                    supplier_id,
                    invoice_no,
                    invoice_paid,
                    final_balance,
                    f"Paid on Purchase Invoice {invoice_no}",
                    now_ts,
                ),
            )

        conn.execute("UPDATE suppliers SET balance = ? WHERE id = ?", (final_balance, supplier_id))
        conn.commit()

    return redirect(
        url_for(
            "purchases",
            success=f"Purchase {invoice_no} recorded ({len(parsed_items)} item(s), Total: ৳{invoice_total:.2f}).",
        )
    )


@app.route("/purchases/return", methods=["POST"])
@login_required
@admin_required
def purchase_return():
    """Record a purchase return / debit note, deduct stock, and sync supplier ledger."""
    supplier_id_raw = request.form.get("supplier_id", "").strip()
    product_id_raw = request.form.get("product_id", "").strip()
    purchase_id_raw = request.form.get("purchase_id", "").strip()
    debit_note_no = request.form.get("debit_note_no", "").strip()
    return_date = request.form.get("return_date", "").strip() or get_today_date()
    qty_raw = request.form.get("quantity_returned", "").strip()
    reason = request.form.get("reason", "").strip()
    notes = request.form.get("notes", "").strip()

    try:
        supplier_id = int(supplier_id_raw)
        product_id = int(product_id_raw)
        qty_returned = float(qty_raw)
        if not math.isfinite(qty_returned) or qty_returned <= 0:
            raise ValueError
    except ValueError:
        return redirect(url_for("purchases", error="Valid supplier, product batch, and positive return quantity are required."))

    if not debit_note_no or reason not in PURCHASE_RETURN_REASONS:
        return redirect(url_for("purchases", error="Debit Note No. and a valid return reason are required."))

    purchase_id: int | None = None
    if purchase_id_raw:
        try:
            purchase_id = int(purchase_id_raw)
        except ValueError:
            purchase_id = None

    now_ts = get_server_timestamp()
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        supplier = conn.execute("SELECT id, name, balance FROM suppliers WHERE id = ?", (supplier_id,)).fetchone()
        product = conn.execute(
            "SELECT id, product_name, batch_number, current_stock, purchase_price, unit, is_active FROM products WHERE id = ?",
            (product_id,),
        ).fetchone()
        if supplier is None or product is None:
            return redirect(url_for("purchases", error="Supplier or product batch not found."))

        curr_stock = float(product["current_stock"])
        if qty_returned > curr_stock + 1e-9:
            return redirect(
                url_for(
                    "purchases",
                    error=f"Cannot return {qty_returned} {product['unit']}; only {curr_stock} {product['unit']} in stock.",
                )
            )

        new_stock = max(0.0, round(curr_stock - qty_returned, 4))
        new_active = 0 if new_stock <= 0 else int(product["is_active"])
        unit_cost = float(product["purchase_price"])
        total_return_amount = round(qty_returned * unit_cost, 2)

        conn.execute(
            "UPDATE products SET current_stock = ?, is_active = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
            (new_stock, new_active, product_id),
        )
        conn.execute(
            """
            INSERT INTO purchase_returns (
                purchase_id, supplier_id, product_id, debit_note_no, return_date,
                quantity_returned, unit_cost, total_return_amount, reason, notes, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                purchase_id,
                supplier_id,
                product_id,
                debit_note_no,
                return_date,
                qty_returned,
                unit_cost,
                total_return_amount,
                reason,
                notes or None,
                now_ts,
            ),
        )

        new_balance = round(float(supplier["balance"] or 0) - total_return_amount, 2)
        conn.execute("UPDATE suppliers SET balance = ? WHERE id = ?", (new_balance, supplier_id))
        conn.execute(
            """
            INSERT INTO supplier_ledger (
                supplier_id, entry_type, reference_no, debit_amount, credit_amount, balance_after, description, created_at
            )
            VALUES (?, 'Return / Debit Note', ?, ?, 0, ?, ?, ?)
            """,
            (
                supplier_id,
                debit_note_no,
                total_return_amount,
                new_balance,
                f"Return ({reason}): {product['product_name']} [{product['batch_number']}] x {qty_returned} {product['unit']}",
                now_ts,
            ),
        )
        conn.commit()

    return redirect(
        url_for(
            "purchases",
            success=f"Debit Note {debit_note_no} recorded: -{qty_returned} {product['unit']}, supplier due reduced by ৳{total_return_amount:.2f}.",
        )
    )


def validate_phone_number(phone: str) -> str | None:
    """Return an error message if a phone number is not exactly 11 numeric digits."""
    if not phone or not phone.isdigit() or len(phone) != 11:
        return "Phone number must be exactly 11 numeric digits."
    return None


@app.route("/api/suppliers/quick-add", methods=["POST"])
@login_required
@admin_required
def quick_add_supplier():
    """Create a supplier from the Purchases page and return JSON."""
    data = request.get_json(silent=True) or request.form
    name = (data.get("name") or "").strip()
    phone = (data.get("phone") or "").strip()
    if not name:
        return {"error": "Supplier name is required."}, 400
    phone_err = validate_phone_number(phone)
    if phone_err:
        return {"error": phone_err}, 400
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        cur = conn.execute(
            "INSERT INTO suppliers (name, phone, balance, created_at) VALUES (?, ?, 0, ?)",
            (name, phone or None, get_server_timestamp()),
        )
        sid = cur.lastrowid
        conn.commit()
    return {"id": sid, "name": name, "phone": phone, "balance": 0.0}, 201


@app.route("/suppliers", methods=["GET", "POST"])
@login_required
@admin_required
def suppliers():
    """Display suppliers list with due balances and allow adding new suppliers."""
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()
        address = request.form.get("address", "").strip()
        if not name:
            return render_template(
                "suppliers.html",
                suppliers=fetch_all_suppliers(active_only=True),
                search_query="",
                error="Supplier name is required.",
            ), 400
        phone_err = validate_phone_number(phone)
        if phone_err:
            return render_template(
                "suppliers.html",
                suppliers=fetch_all_suppliers(active_only=True),
                search_query="",
                error=phone_err,
            ), 400
        with get_db_connection() as conn:
            ensure_purchases_schema(conn)
            conn.execute(
                "INSERT INTO suppliers (name, phone, email, address, balance, created_at) VALUES (?, ?, ?, ?, 0, ?)",
                (name, phone or None, email or None, address or None, get_server_timestamp()),
            )
            conn.commit()
        return redirect(url_for("suppliers"))

    search_query = request.args.get("q", "").strip()
    return render_template(
        "suppliers.html",
        suppliers=fetch_all_suppliers(search_query),
        search_query=search_query,
        error=None,
    )


@app.route("/suppliers/<int:supplier_id>/toggle-active", methods=["POST"])
@login_required
@admin_required
def toggle_supplier_active(supplier_id: int):
    """Toggle a supplier's active/inactive status without deleting the record."""
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        supplier = conn.execute(
            "SELECT id, COALESCE(is_active, 1) AS is_active FROM suppliers WHERE id = ?",
            (supplier_id,),
        ).fetchone()
        if supplier is None:
            abort(404)
        new_status = 0 if supplier["is_active"] else 1
        conn.execute("UPDATE suppliers SET is_active = ? WHERE id = ?", (new_status, supplier_id))
        conn.commit()
    return redirect(url_for("suppliers"))


@app.route("/suppliers/<int:supplier_id>/edit", methods=["POST"])
@login_required
@admin_required
def edit_supplier(supplier_id: int):
    """Update supplier details (name, phone, email, address) from the supplier ledger page."""
    name = request.form.get("name", "").strip()
    phone = request.form.get("phone", "").strip()
    email = request.form.get("email", "").strip()
    address = request.form.get("address", "").strip()

    if not name:
        return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, error="Supplier name is required."))
    phone_err = validate_phone_number(phone)
    if phone_err:
        return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, error=phone_err))

    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        supplier = conn.execute("SELECT id FROM suppliers WHERE id = ?", (supplier_id,)).fetchone()
        if supplier is None:
            abort(404)
        conn.execute(
            "UPDATE suppliers SET name = ?, phone = ?, email = ?, address = ? WHERE id = ?",
            (name, phone or None, email or None, address or None, supplier_id),
        )
        conn.commit()

    return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, success="Supplier details updated."))


@app.route("/suppliers/<int:supplier_id>")
@login_required
@admin_required
def supplier_ledger_view(supplier_id: int):
    """Display a supplier's full account ledger (purchases, payments, and returns)."""
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        supplier = conn.execute("SELECT * FROM suppliers WHERE id = ?", (supplier_id,)).fetchone()
        if supplier is None:
            abort(404)
        ledger = conn.execute(
            "SELECT * FROM supplier_ledger WHERE supplier_id = ? ORDER BY id DESC",
            (supplier_id,),
        ).fetchall()
    return render_template(
        "supplier_ledger.html",
        supplier=supplier,
        ledger=ledger,
        error=request.args.get("error"),
        success=request.args.get("success"),
    )


@app.route("/suppliers/<int:supplier_id>/payment", methods=["POST"])
@login_required
@admin_required
def supplier_payment(supplier_id: int):
    """Record a payment to a supplier, settle open due purchases FIFO, and post to supplier_ledger."""
    amount_raw = request.form.get("amount", "").strip()
    ref_no = request.form.get("reference_no", "").strip() or "PAY"
    next_target = "purchase_history" if request.form.get("next") == "purchase_history" else "supplier_ledger_view"

    try:
        amount = float(amount_raw)
        if not math.isfinite(amount) or amount <= 0:
            raise ValueError
    except ValueError:
        if next_target == "purchase_history":
            return redirect(url_for("purchase_history", error="Payment amount must be positive."))
        return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, error="Amount must be positive."))

    now_ts = get_server_timestamp()
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        supplier = conn.execute("SELECT id, name, balance FROM suppliers WHERE id = ?", (supplier_id,)).fetchone()
        if supplier is None:
            abort(404)

        current_due = round(float(supplier["balance"] or 0), 2)
        if current_due <= 0.005:
            err = f"{supplier['name']} balance is already settled (৳0.00). No payment is needed."
            if next_target == "purchase_history":
                return redirect(url_for("purchase_history", error=err))
            return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, error=err))

        if amount > current_due + 0.005:
            err = f"Payment amount (৳{amount:.2f}) cannot exceed the current due balance (৳{current_due:.2f})."
            if next_target == "purchase_history":
                return redirect(url_for("purchase_history", error=err))
            return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, error=err))

        new_balance = round(current_due - amount, 2)
        conn.execute("UPDATE suppliers SET balance = ? WHERE id = ?", (new_balance, supplier_id))

        # Apply payment FIFO against open due purchases
        remaining_pay = amount
        due_rows = conn.execute(
            """
            SELECT id, total_amount, paid_amount, due_amount
            FROM purchases
            WHERE supplier_id = ? AND due_amount > 0.005
            ORDER BY purchase_date ASC, id ASC
            """,
            (supplier_id,),
        ).fetchall()
        for row in due_rows:
            if remaining_pay <= 0.0001:
                break
            apply_amt = round(min(remaining_pay, float(row["due_amount"])), 2)
            new_paid = round(float(row["paid_amount"]) + apply_amt, 2)
            new_due = round(max(0.0, float(row["due_amount"]) - apply_amt), 2)
            new_status = "Paid" if new_due <= 0.005 else "Partial"
            conn.execute(
                "UPDATE purchases SET paid_amount = ?, due_amount = ?, payment_status = ? WHERE id = ?",
                (new_paid, new_due, new_status, row["id"]),
            )
            remaining_pay = round(remaining_pay - apply_amt, 2)

        conn.execute(
            """
            INSERT INTO supplier_ledger (
                supplier_id, entry_type, reference_no, debit_amount, credit_amount, balance_after, description, created_at
            )
            VALUES (?, 'Payment', ?, ?, 0, ?, ?, ?)
            """,
            (supplier_id, ref_no, amount, new_balance, f"Payment to supplier ({ref_no})", now_ts),
        )
        conn.commit()

    if next_target == "purchase_history":
        return redirect(url_for("purchase_history", success=f"Recorded payment of ৳{amount:.2f} for {supplier['name']}."))
    return redirect(url_for("supplier_ledger_view", supplier_id=supplier_id, success=f"Recorded payment of ৳{amount:.2f}."))


@app.route("/products")
@login_required
@admin_required
def products():
    """Render the product inventory management page."""
    search_query = request.args.get("q", "").strip()
    return render_products(search_query=search_query)


@app.route("/products/<int:product_id>/ledger")
@login_required
@admin_required
def product_ledger(product_id: int):
    """Render a consolidated product ledger aggregating purchases, sales, investment, and profit."""
    product = fetch_product_by_id(product_id)
    if product is None:
        abort(404)

    target_name = product["product_name"]
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        batch_rows = conn.execute(
            """
            SELECT id, product_name, batch_number, expiry_date, expiry_alert_days, category,
                   purchase_price, selling_price, current_stock, min_stock_threshold, unit, is_active
            FROM products
            WHERE LOWER(TRIM(product_name)) = LOWER(TRIM(?))
              AND NOT (
                  COALESCE(batch_number, '') LIKE 'SKU-%'
                  AND purchase_price = 0
                  AND selling_price = 0
                  AND current_stock = 0
              )
            ORDER BY COALESCE(expiry_date, '9999-12-31') ASC, id ASC
            """,
            (target_name,),
        ).fetchall()
        purchase_rows = conn.execute(
            """
            SELECT p.id, p.invoice_no, p.purchase_date, p.batch_number, p.added_stock,
                   p.selling_unit, p.base_unit_cost, p.total_amount, p.created_at,
                   s.name AS supplier_name
            FROM purchases p
            JOIN suppliers s ON s.id = p.supplier_id
            WHERE LOWER(TRIM(p.product_name)) = LOWER(TRIM(?))
              AND p.added_stock > 0
            ORDER BY p.purchase_date DESC, p.id DESC
            """,
            (target_name,),
        ).fetchall()
        purchase_return_rows = conn.execute(
            """
            SELECT r.id, r.debit_note_no, r.return_date, r.quantity_returned, r.unit_cost,
                   r.total_return_amount, r.reason, r.created_at,
                   pr.batch_number, pr.unit, s.name AS supplier_name
            FROM purchase_returns r
            JOIN products pr ON pr.id = r.product_id
            JOIN suppliers s ON s.id = r.supplier_id
            WHERE LOWER(TRIM(pr.product_name)) = LOWER(TRIM(?))
            ORDER BY r.return_date DESC, r.id DESC
            """,
            (target_name,),
        ).fetchall()
        sale_rows = conn.execute(
            """
            SELECT sa.id, sa.invoice_id, sa.quantity_sold, sa.unit_price, sa.total_amount, sa.sold_at,
                   pr.batch_number, pr.unit, pr.purchase_price
            FROM sales sa
            JOIN products pr ON pr.id = sa.product_id
            WHERE LOWER(TRIM(pr.product_name)) = LOWER(TRIM(?))
            ORDER BY sa.sold_at DESC, sa.id DESC
            """,
            (target_name,),
        ).fetchall()

    transactions: list[dict] = []
    total_purchased_qty = 0.0
    gross_investment = 0.0
    for p in purchase_rows:
        qty = float(p["added_stock"] or 0)
        amt = float(p["total_amount"] or 0)
        total_purchased_qty = round(total_purchased_qty + qty, 4)
        gross_investment = round(gross_investment + amt, 2)
        transactions.append(
            {
                "tx_date": p["purchase_date"],
                "sort_ts": p["created_at"] or p["purchase_date"],
                "tx_type": "Purchase",
                "reference": f"Invoice {p['invoice_no']}",
                "batch_number": p["batch_number"],
                "party": p["supplier_name"],
                "quantity": qty,
                "unit": p["selling_unit"],
                "unit_price": float(p["base_unit_cost"] or 0),
                "total_amount": amt,
                "profit": None,
            }
        )

    total_purchase_returns_qty = 0.0
    total_purchase_returns_amount = 0.0
    for r in purchase_return_rows:
        r_qty = float(r["quantity_returned"] or 0)
        r_amt = float(r["total_return_amount"] or 0)
        total_purchase_returns_qty = round(total_purchase_returns_qty + r_qty, 4)
        total_purchase_returns_amount = round(total_purchase_returns_amount + r_amt, 2)
        transactions.append(
            {
                "tx_date": r["return_date"],
                "sort_ts": r["created_at"] or r["return_date"],
                "tx_type": "Purchase Return",
                "reference": f"Debit Note {r['debit_note_no']} ({r['reason']})",
                "batch_number": r["batch_number"],
                "party": r["supplier_name"],
                "quantity": r_qty,
                "unit": r["unit"],
                "unit_price": float(r["unit_cost"] or 0),
                "total_amount": r_amt,
                "profit": None,
            }
        )

    total_investment = round(gross_investment - total_purchase_returns_amount, 2)

    total_sold_qty = 0.0
    total_revenue = 0.0
    total_cogs = 0.0
    for s in sale_rows:
        qty = float(s["quantity_sold"] or 0)
        rev = float(s["total_amount"] or 0)
        cogs = round(qty * float(s["purchase_price"] or 0), 2)
        profit = round(rev - cogs, 2)
        total_sold_qty = round(total_sold_qty + qty, 4)
        total_revenue = round(total_revenue + rev, 2)
        total_cogs = round(total_cogs + cogs, 2)
        transactions.append(
            {
                "tx_date": s["sold_at"],
                "sort_ts": s["sold_at"],
                "tx_type": "Sale",
                "reference": f"Invoice #{s['invoice_id']}" if s["invoice_id"] else f"Sale #{s['id']}",
                "batch_number": s["batch_number"],
                "party": None,
                "quantity": qty,
                "unit": s["unit"],
                "unit_price": float(s["unit_price"] or 0),
                "total_amount": rev,
                "profit": profit,
            }
        )

    transactions.sort(key=lambda t: t["sort_ts"], reverse=True)
    total_profit = round(total_revenue - total_cogs, 2)
    current_stock_total = round(sum(float(b["current_stock"] or 0) for b in batch_rows), 4)

    _, expiry_status_by_id = compute_expiry_alerts(batch_rows)
    return render_template(
        "product_ledger.html",
        product=product,
        batches=batch_rows,
        expiry_status_by_id=expiry_status_by_id,
        transactions=transactions,
        total_purchased_qty=total_purchased_qty,
        total_investment=total_investment,
        gross_investment=gross_investment,
        total_purchase_returns_qty=total_purchase_returns_qty,
        total_purchase_returns_amount=total_purchase_returns_amount,
        total_sold_qty=total_sold_qty,
        total_revenue=total_revenue,
        total_cogs=total_cogs,
        total_profit=total_profit,
        current_stock_total=current_stock_total,
        batch_count=len(batch_rows),
    )


@app.route("/inventory")
@login_required
@admin_required
def inventory_stock():
    """Render the stock monitoring view highlighting low stock, out of stock, and expiring items."""
    active_filter = request.args.get("filter", "all").strip().lower()
    if active_filter not in {"all", "out_of_stock", "low_stock", "expiring", "expired", "expiring_soon"}:
        active_filter = "all"
    search_query = request.args.get("q", "").strip()
    q_lower = search_query.lower()

    all_products = fetch_all_products()
    _, expiry_status_by_id = compute_expiry_alerts(all_products)
    low_stock_list, out_of_stock_list, stock_status_by_name = compute_stock_alerts(all_products)

    # Compute stock valuation per product, 30-day sales velocity, and latest supplier mapping
    valuation_by_name: dict[str, float] = {}
    for p in all_products:
        if bool(p["is_active"]) and float(p["current_stock"] or 0) > 0:
            k = p["product_name"].strip().lower()
            valuation_by_name[k] = round(
                valuation_by_name.get(k, 0.0) + float(p["current_stock"]) * float(p["purchase_price"] or 0),
                2,
            )

    today_str = get_today_date()
    sold_30d_by_name: dict[str, float] = {}
    supplier_by_batch: dict[str, str] = {}
    supplier_by_name: dict[str, str] = {}
    with get_db_connection() as conn:
        ensure_purchases_schema(conn)
        vel_rows = conn.execute(
            """
            SELECT LOWER(TRIM(pr.product_name)) AS pname,
                   COALESCE(SUM(s.quantity_sold), 0.0) AS qty_sold
            FROM sales s
            JOIN products pr ON pr.id = s.product_id
            WHERE DATE(s.sold_at) >= DATE(?, '-30 days')
            GROUP BY LOWER(TRIM(pr.product_name))
            """,
            (today_str,),
        ).fetchall()
        for r in vel_rows:
            sold_30d_by_name[r["pname"]] = round(float(r["qty_sold"] or 0), 4)

        sup_rows = conn.execute(
            """
            SELECT p.batch_number, p.product_name, sup.name AS supplier_name
            FROM purchases p
            JOIN suppliers sup ON sup.id = p.supplier_id
            ORDER BY p.purchase_date DESC, p.id DESC
            """
        ).fetchall()
        for r in sup_rows:
            bkey = (r["batch_number"] or "").strip().lower()
            pkey = (r["product_name"] or "").strip().lower()
            if bkey and bkey not in supplier_by_batch:
                supplier_by_batch[bkey] = r["supplier_name"]
            if pkey and pkey not in supplier_by_name:
                supplier_by_name[pkey] = r["supplier_name"]

    attention_items: list[dict] = []
    out_of_stock_count = len(out_of_stock_list)
    low_stock_count = len([x for x in low_stock_list if x["is_low_stock"]])
    expired_count = 0
    expiring_soon_count = 0
    seen_stock_keys: set[str] = set()

    # 1. Aggregated product-level stock alerts (out of stock / low stock across all active sellable batches)
    for key, prod_status in stock_status_by_name.items():
        if not (prod_status["is_out_of_stock"] or prod_status["is_low_stock"]):
            continue
        seen_stock_keys.add(key)
        sold_30d = sold_30d_by_name.get(key, 0.0)
        attention_items.append(
            {
                "id": prod_status["id"],
                "product_name": prod_status["product_name"],
                "batch_number": prod_status["batch_number"],
                "category": prod_status["category"],
                "unit": prod_status["unit"],
                "current_stock": prod_status["current_stock"],
                "min_stock_threshold": prod_status["min_stock_threshold"],
                "stock_valuation": valuation_by_name.get(key, 0.0),
                "sold_30d": sold_30d,
                "movement_status": "Fast Moving" if sold_30d >= 5 else "Slow Moving",
                "supplier_name": supplier_by_name.get(key, ""),
                "expiry_date": None,
                "days_remaining": None,
                "is_out_of_stock": prod_status["is_out_of_stock"],
                "is_low_stock": prod_status["is_low_stock"],
                "is_expired": False,
                "is_expiring_soon": False,
                "is_critical": prod_status["is_out_of_stock"],
            }
        )

    # 2. Active sellable batches with expiry alerts (without re-triggering stock alerts for zero-stock batches)
    for p in all_products:
        exp = expiry_status_by_id.get(p["id"])
        if not (exp and exp["is_alert"]):
            continue
        is_expired = exp["days_remaining"] < 0
        is_expiring_soon = exp["days_remaining"] >= 0
        if is_expired:
            expired_count += 1
        else:
            expiring_soon_count += 1

        pkey = p["product_name"].strip().lower()
        bkey = (p["batch_number"] or "").strip().lower()
        prod_status = stock_status_by_name.get(pkey, {})
        sold_30d = sold_30d_by_name.get(pkey, 0.0)
        attention_items.append(
            {
                "id": p["id"],
                "product_name": p["product_name"],
                "batch_number": p["batch_number"],
                "category": p["category"],
                "unit": p["unit"],
                "current_stock": p["current_stock"],
                "min_stock_threshold": p["min_stock_threshold"],
                "stock_valuation": round(float(p["current_stock"] or 0) * float(p["purchase_price"] or 0), 2),
                "sold_30d": sold_30d,
                "movement_status": "Fast Moving" if sold_30d >= 5 else "Slow Moving",
                "supplier_name": supplier_by_batch.get(bkey) or supplier_by_name.get(pkey, ""),
                "expiry_date": p["expiry_date"],
                "days_remaining": exp["days_remaining"],
                "is_out_of_stock": bool(prod_status.get("is_out_of_stock")),
                "is_low_stock": bool(prod_status.get("is_low_stock")),
                "is_expired": is_expired,
                "is_expiring_soon": is_expiring_soon,
                "is_critical": is_expired or bool(prod_status.get("is_out_of_stock")),
            }
        )

    attention_items.sort(
        key=lambda x: (
            0 if x["is_critical"] else 1,
            0 if x["is_expired"] else 1,
            0 if x["is_out_of_stock"] else 1,
            x["days_remaining"] if x["days_remaining"] is not None else 99999,
            x["current_stock"],
        )
    )

    total_attention_count = len(attention_items)

    filtered = attention_items
    if active_filter == "out_of_stock":
        filtered = [i for i in filtered if i["is_out_of_stock"]]
    elif active_filter == "low_stock":
        filtered = [i for i in filtered if i["is_low_stock"]]
    elif active_filter == "expired":
        filtered = [i for i in filtered if i["is_expired"]]
    elif active_filter == "expiring_soon":
        filtered = [i for i in filtered if i["is_expiring_soon"]]
    elif active_filter == "expiring":
        filtered = [i for i in filtered if i["is_expired"] or i["is_expiring_soon"]]

    if q_lower:
        filtered = [
            i for i in filtered
            if q_lower in i["product_name"].lower()
            or q_lower in (i["batch_number"] or "").lower()
            or q_lower in i["category"].lower()
        ]

    seen_sug: set[str] = set()
    product_suggestions: list[dict] = []
    for i in attention_items:
        k = i["product_name"].strip().lower()
        if k not in seen_sug:
            seen_sug.add(k)
            product_suggestions.append(
                {
                    "name": i["product_name"],
                    "category": i["category"],
                }
            )

    return render_template(
        "inventory.html",
        items=filtered,
        product_suggestions=product_suggestions,
        active_filter=active_filter,
        search_query=search_query,
        out_of_stock_count=out_of_stock_count,
        low_stock_count=low_stock_count,
        expired_count=expired_count,
        expiring_soon_count=expiring_soon_count,
        total_attention_count=total_attention_count,
    )


@app.route("/stock-adjustment", methods=["GET", "POST"])
@login_required
@admin_required
def stock_adjustment():
    """Render the Stock Adjustment page and process inventory adjustments with audit logging."""
    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()
    product_filter = request.args.get("q", "").strip()
    reason_filter = request.args.get("reason", "").strip()

    def _render_adjustment_page(
        error: str | None = None,
        success: str | None = None,
        form_data=None,
        status: int = 200,
    ):
        all_products = fetch_all_products()
        return (
            render_template(
                "stock_adjustment.html",
                products=all_products,
                products_json=[dict(p) for p in all_products],
                reasons=ADJUSTMENT_REASONS,
                adjustments=fetch_recent_adjustments(
                    start_date=start_date,
                    end_date=end_date,
                    product_query=product_filter,
                    reason=reason_filter,
                ),
                start_date=start_date,
                end_date=end_date,
                product_filter=product_filter,
                reason_filter=reason_filter,
                form_data=form_data or {},
                error=error,
                success=success,
            ),
            status,
        )

    if request.method == "GET":
        return _render_adjustment_page()

    product_id_raw = request.form.get("product_id", "").strip()
    adjustment_type = request.form.get("adjustment_type", "deduct").strip().lower()
    qty_raw = request.form.get("quantity", "").strip()
    reason = request.form.get("reason", "").strip()
    notes = request.form.get("notes", "").strip()

    try:
        product_id = int(product_id_raw)
    except ValueError:
        return _render_adjustment_page(
            error="Please select a valid product batch.",
            form_data=request.form,
            status=400,
        )

    product = fetch_product_by_id(product_id)
    if product is None:
        return _render_adjustment_page(
            error="Selected product batch was not found.",
            form_data=request.form,
            status=404,
        )

    if adjustment_type not in {"deduct", "add"}:
        return _render_adjustment_page(
            error="Invalid adjustment type.",
            form_data=request.form,
            status=400,
        )

    if reason not in ADJUSTMENT_REASONS:
        return _render_adjustment_page(
            error="Please select a valid adjustment reason.",
            form_data=request.form,
            status=400,
        )

    if not qty_raw.isdigit() or int(qty_raw) <= 0:
        return _render_adjustment_page(
            error="Quantity to adjust must be a positive whole number (integer).",
            form_data=request.form,
            status=400,
        )
    qty = int(qty_raw)

    previous_stock = float(product["current_stock"])
    if adjustment_type == "deduct":
        if qty > previous_stock + 1e-9:
            return _render_adjustment_page(
                error=f"Cannot deduct {qty} {product['unit']}; only {previous_stock} {product['unit']} in stock.",
                form_data=request.form,
                status=400,
            )
        new_stock = max(0.0, round(previous_stock - qty, 4))
    else:
        new_stock = round(previous_stock + qty, 4)

    new_is_active = 0 if new_stock <= 0 else int(product["is_active"])
    adjusted_by = session.get("username", "admin")
    adjusted_at = get_server_timestamp()

    with get_db_connection() as conn:
        ensure_stock_adjustments_table(conn)
        conn.execute(
            "UPDATE products SET current_stock = ?, is_active = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
            (new_stock, new_is_active, product_id),
        )
        conn.execute(
            """
            INSERT INTO stock_adjustments (
                product_id, product_name, batch_number, adjustment_type,
                quantity_adjusted, previous_stock, new_stock, reason, notes,
                adjusted_by, adjusted_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                product_id,
                product["product_name"],
                product["batch_number"],
                adjustment_type,
                qty,
                previous_stock,
                new_stock,
                reason,
                notes or None,
                adjusted_by,
                adjusted_at,
            ),
        )
        conn.commit()

    sign = "-" if adjustment_type == "deduct" else "+"
    return _render_adjustment_page(
        success=(
            f"Adjusted {product['product_name']} [{product['batch_number']}] by "
            f"{sign}{qty} {product['unit']} ({reason}). New stock: {new_stock} {product['unit']}."
        ),
        form_data={},
    )


def is_batch_number_taken(batch_number: str, exclude_product_id: int | None = None) -> bool:
    """Return True if batch_number already exists on another product."""
    with get_db_connection() as conn:
        if exclude_product_id is not None:
            row = conn.execute(
                "SELECT 1 FROM products WHERE LOWER(batch_number) = LOWER(?) AND id != ? LIMIT 1",
                (batch_number, exclude_product_id),
            ).fetchone()
        else:
            row = conn.execute(
                "SELECT 1 FROM products WHERE LOWER(batch_number) = LOWER(?) LIMIT 1",
                (batch_number,),
            ).fetchone()
        return row is not None


def _render_add_page(
    error: str | None = None,
    success: str | None = None,
    form_data=None,
    status: int = 200,
):
    """Render the dedicated Add Product page."""
    return (
        render_template(
            "add_product.html",
            categories=get_category_names(),
            category_tree=get_active_category_tree(),
            units=VALID_UNITS,
            default_min_stock=DEFAULT_MIN_STOCK_THRESHOLD,
            default_expiry_alert_days=DEFAULT_EXPIRY_ALERT_DAYS,
            form_data=form_data or {},
            error=error,
            success=success,
        ),
        status,
    )


def ensure_products_sku_column(conn: sqlite3.Connection) -> None:
    """Add sku column to products table if missing."""
    cols = {row["name"] for row in conn.execute("PRAGMA table_info(products)").fetchall()}
    if "sku" not in cols:
        conn.execute("ALTER TABLE products ADD COLUMN sku TEXT")


@app.route("/add", methods=["GET", "POST"])
@login_required
@admin_required
def add_product():
    """Display the dedicated Add Product page and insert a new master product on POST."""
    if request.method == "GET":
        return _render_add_page()

    from_add_page = request.form.get("source") == "add_page"
    if from_add_page:
        product_name = request.form.get("product_name", "").strip()
        sku = request.form.get("sku", "").strip()
        category = request.form.get("category", "").strip()
        unit = request.form.get("unit", "").strip()
        min_stock_raw = request.form.get("min_stock_threshold", "").strip()

        if not product_name or not sku or not category or not unit or not min_stock_raw:
            return _render_add_page(
                error="Product Name, SKU, Category, Unit, and Min Stock Alert are required.",
                form_data=request.form,
                status=400,
            )
        if category not in set(get_category_names()):
            return _render_add_page(error="Please select a valid category.", form_data=request.form, status=400)
        if unit not in set(VALID_UNIT_VALUES):
            return _render_add_page(error="Please select a valid unit.", form_data=request.form, status=400)
        try:
            min_stock = float(min_stock_raw)
            if not math.isfinite(min_stock) or min_stock < 0:
                raise ValueError
        except ValueError:
            return _render_add_page(
                error="Min Stock Alert must be a valid non-negative number.",
                form_data=request.form,
                status=400,
            )

        batch_placeholder = f"SKU-{sku}"
        with get_db_connection() as conn:
            ensure_products_sku_column(conn)
            dup_sku = conn.execute(
                "SELECT 1 FROM products WHERE LOWER(COALESCE(sku, '')) = LOWER(?) OR LOWER(batch_number) = LOWER(?) LIMIT 1",
                (sku, batch_placeholder),
            ).fetchone()
            if dup_sku is not None:
                return _render_add_page(
                    error=f"SKU '{sku}' already exists. Please use a unique SKU.",
                    form_data=request.form,
                    status=400,
                )
            conn.execute(
                """
                INSERT INTO products (
                    product_name, sku, batch_number, expiry_date, expiry_alert_days,
                    category, purchase_price, selling_price, current_stock,
                    min_stock_threshold, unit, is_active
                )
                VALUES (?, ?, ?, NULL, ?, ?, 0, 0, 0, ?, ?, 0)
                """,
                (
                    product_name,
                    sku,
                    batch_placeholder,
                    DEFAULT_EXPIRY_ALERT_DAYS,
                    category,
                    min_stock,
                    unit,
                ),
            )
            conn.commit()

        return _render_add_page(
            success=f"Product '{product_name}' (SKU: {sku}) added successfully!",
            form_data={},
        )
    values, error = parse_product_form(request.form)
    if error is not None:
        if from_add_page:
            return _render_add_page(error=error, form_data=request.form, status=400)
        return render_index(error=error, status=400)

    batch_number = values[1]
    if is_batch_number_taken(batch_number):
        msg = f"Batch number '{batch_number}' already exists. Please use a unique batch number."
        if from_add_page:
            return _render_add_page(error=msg, form_data=request.form, status=400)
        return render_index(error=msg, status=400)

    current_stock = values[7]
    is_active = 1 if current_stock > 0 else 0

    try:
        with get_db_connection() as conn:
            conn.execute(
                """
                INSERT INTO products (
                    product_name,
                    batch_number,
                    expiry_date,
                    expiry_alert_days,
                    category,
                    purchase_price,
                    selling_price,
                    current_stock,
                    min_stock_threshold,
                    unit,
                    is_active
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (*values, is_active),
            )
            conn.commit()
    except sqlite3.IntegrityError:
        msg = f"Batch number '{batch_number}' already exists. Please use a unique batch number."
        if from_add_page:
            return _render_add_page(error=msg, form_data=request.form, status=400)
        return render_index(error=msg, status=400)

    if from_add_page:
        return _render_add_page(
            success=f"Product '{values[0]}' (Batch: {batch_number}) added successfully!",
            form_data={},
        )
    return redirect(url_for("products"))


@app.route("/edit/<int:product_id>", methods=["GET", "POST"])
@login_required
@admin_required
def edit_product(product_id: int):
    """Display the edit form for a product and save updates to the database."""
    product = fetch_product_by_id(product_id)
    if product is None:
        abort(404)

    if request.method == "POST":
        active_date, is_closed = get_session_state()
        if is_closed:
            return (
                render_template(
                    "edit.html",
                    product=product,
                    categories=get_category_names(),
                    category_tree=get_active_category_tree(),
                    units=VALID_UNITS,
                    error=f"Day {active_date} has been closed. Start a new day before editing products.",
                ),
                400,
            )

        values, error = parse_product_form(
            request.form,
            existing_category=product["category"],
            existing_unit=product["unit"],
        )
        if error is not None:
            return (
                render_template(
                    "edit.html",
                    product=product,
                    categories=get_category_names(),
                    category_tree=get_active_category_tree(),
                    units=VALID_UNITS,
                    error=error,
                ),
                400,
            )

        batch_number = values[1]
        if is_batch_number_taken(batch_number, exclude_product_id=product_id):
            return (
                render_template(
                    "edit.html",
                    product=product,
                    categories=get_category_names(),
                    category_tree=get_active_category_tree(),
                    units=VALID_UNITS,
                    error=f"Batch number '{batch_number}' already exists. Please use a unique batch number.",
                ),
                400,
            )

        current_stock = values[7]
        is_active = 1 if (current_stock > 0 and request.form.get("is_active") == "1") else 0

        try:
            with get_db_connection() as conn:
                conn.execute(
                    """
                    UPDATE products
                    SET product_name = ?,
                        batch_number = ?,
                        expiry_date = ?,
                        expiry_alert_days = ?,
                        category = ?,
                        purchase_price = ?,
                        selling_price = ?,
                        current_stock = ?,
                        min_stock_threshold = ?,
                        unit = ?,
                        is_active = ?,
                        updated_at = CURRENT_TIMESTAMP
                    WHERE id = ?
                    """,
                    (*values, is_active, product_id),
                )
                conn.commit()
        except sqlite3.IntegrityError:
            return (
                render_template(
                    "edit.html",
                    product=product,
                    categories=get_category_names(),
                    category_tree=get_active_category_tree(),
                    units=VALID_UNITS,
                    error=f"Batch number '{batch_number}' already exists. Please use a unique batch number.",
                ),
                400,
            )

        return redirect(url_for("index"))

    return render_template(
        "edit.html",
        product=product,
        categories=VALID_CATEGORIES,
        category_tree=get_active_category_tree(),
        units=VALID_UNITS,
    )


@app.route("/toggle-active/<int:product_id>", methods=["POST"])
@login_required
@admin_required
def toggle_product_active(product_id: int):
    """Manually toggle a product batch's active status (requiring stock > 0 to activate)."""
    product = fetch_product_by_id(product_id)
    if product is None:
        abort(404)

    new_status = 0 if product["is_active"] else 1
    next_target = "products" if request.form.get("next") == "products" else "index"
    if new_status == 1 and product["current_stock"] <= 0:
        err_msg = f"Cannot activate {product['product_name']} [{product['batch_number']}] with zero stock."
        if next_target == "products":
            return render_products(error=err_msg, status=400)
        return render_index(error=err_msg, status=400)

    with get_db_connection() as conn:
        conn.execute(
            "UPDATE products SET is_active = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
            (new_status, product_id),
        )
        conn.commit()

    return redirect(url_for(next_target))


def _parse_sale_items(form) -> tuple[dict[int, float] | None, str | None]:
    """Parse cart_items JSON (or single product_id/quantity_sold) into {product_id: qty}."""
    raw_cart = form.get("cart_items", "").strip()
    items: list[dict] = []

    if raw_cart:
        try:
            parsed = json.loads(raw_cart)
        except json.JSONDecodeError:
            return None, "Invalid cart data."
        if not isinstance(parsed, list) or len(parsed) == 0:
            return None, "Your cart is empty. Add at least one product."
        items = parsed
    else:
        items = [{"product_id": form.get("product_id", ""), "quantity_sold": form.get("quantity_sold", "")}]

    aggregated: dict[int, float] = {}
    for entry in items:
        if not isinstance(entry, dict):
            return None, "Invalid cart item format."
        try:
            pid = int(entry.get("product_id", ""))
            qty = round(float(entry.get("quantity_sold", "")), 4)
        except (TypeError, ValueError):
            return None, "Please select valid products and quantities."
        if not math.isfinite(qty) or qty <= 0:
            return None, "Quantity sold must be greater than 0."
        aggregated[pid] = round(aggregated.get(pid, 0.0) + qty, 4)

    return aggregated, None


@app.route("/sell", methods=["POST"])
@login_required
def record_sale():
    """Record one or more product sales and deduct sold quantities from current stock."""
    session_date, is_closed = get_session_state()
    if is_closed:
        return render_index(
            error=f"Day {session_date} has already been closed. Ask an Admin to start a new day.",
            status=400,
        )

    aggregated, error = _parse_sale_items(request.form)
    if error is not None or not aggregated:
        return render_index(error=error or "Your cart is empty.", status=400)

    customer_id_raw = request.form.get("customer_id", "").strip()
    customer_id: int | None = None
    if customer_id_raw:
        try:
            customer_id = int(customer_id_raw)
        except ValueError:
            return render_index(error="Invalid customer selection.", status=400)

    paid_raw = request.form.get("paid_amount", "").strip()
    paid_amount_override: float | None = None
    if paid_raw != "":
        try:
            paid_amount_override = float(paid_raw)
            if not math.isfinite(paid_amount_override) or paid_amount_override < 0:
                raise ValueError
        except ValueError:
            return render_index(error="Paid amount must be a valid non-negative number.", status=400)

    sale_timestamp = get_server_timestamp()
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        if customer_id is not None:
            cust = conn.execute("SELECT id FROM customers WHERE id = ?", (customer_id,)).fetchone()
            if cust is None:
                return render_index(error="Selected customer was not found.", status=404)

        invoice_cursor = conn.execute(
            "INSERT INTO invoices (total_amount, created_at, customer_id) VALUES (0, ?, ?)",
            (sale_timestamp, customer_id),
        )
        invoice_id = invoice_cursor.lastrowid
        grand_total = 0.0
        batch_remaining_stock: dict[int, float] = {}
        promo_cart_lines: list[dict] = []

        for product_id, quantity_sold in aggregated.items():
            selected = conn.execute(
                "SELECT id, product_name, category, unit FROM products WHERE id = ?",
                (product_id,),
            ).fetchone()
            if selected is None:
                conn.rollback()
                return render_index(error="One of the selected products was not found.", status=404)

            if selected["unit"] not in FRACTIONAL_UNITS and not float(quantity_sold).is_integer():
                conn.rollback()
                return render_index(
                    error=f"Quantity for {selected['product_name']} ({selected['unit']}) must be a whole number.",
                    status=400,
                )

            batches = conn.execute(
                """
                SELECT id, product_name, category, batch_number, expiry_date, selling_price, current_stock, unit
                FROM products
                WHERE LOWER(TRIM(product_name)) = LOWER(TRIM(?))
                  AND is_active = 1
                  AND current_stock > 0
                ORDER BY COALESCE(expiry_date, '9999-12-31') ASC, created_at ASC, id ASC
                """,
                (selected["product_name"],),
            ).fetchall()

            for b in batches:
                if b["id"] not in batch_remaining_stock:
                    batch_remaining_stock[b["id"]] = float(b["current_stock"])

            total_available = round(sum(batch_remaining_stock[b["id"]] for b in batches), 4)
            if quantity_sold > total_available + 1e-9:
                conn.rollback()
                return render_index(
                    error=(
                        f"Insufficient stock for {selected['product_name']} "
                        f"(available across batches: {total_available})."
                    ),
                    status=400,
                )

            remaining_to_sell = quantity_sold
            batch_allocations: list[dict] = []
            for b in batches:
                if remaining_to_sell <= 1e-9:
                    break
                avail = batch_remaining_stock[b["id"]]
                if avail <= 1e-9:
                    continue

                take = round(min(remaining_to_sell, avail), 4)
                cursor = conn.execute(
                    """
                    UPDATE products
                    SET current_stock = ROUND(MAX(0, current_stock - ?), 4),
                        is_active = CASE
                            WHEN ROUND(MAX(0, current_stock - ?), 4) <= 0 THEN 0
                            ELSE is_active
                        END,
                        updated_at = CURRENT_TIMESTAMP
                    WHERE id = ? AND is_active = 1 AND current_stock + 1e-9 >= ?
                    """,
                    (take, take, b["id"], take),
                )
                if cursor.rowcount != 1:
                    conn.rollback()
                    return render_index(error="Stock changed before sale could be recorded.", status=409)

                batch_remaining_stock[b["id"]] = round(avail - take, 4)
                remaining_to_sell = round(remaining_to_sell - take, 4)

                batch_allocations.append(
                    {
                        "batch_id": b["id"],
                        "quantity": take,
                        "unit_price": b["selling_price"],
                        "line_total": round(b["selling_price"] * take, 2),
                    }
                )

            item_line_total = 0.0
            for alloc in batch_allocations:
                grand_total = round(grand_total + alloc["line_total"], 2)
                item_line_total = round(item_line_total + alloc["line_total"], 2)
                conn.execute(
                    """
                    INSERT INTO sales (invoice_id, product_id, quantity_sold, unit_price, total_amount, sold_at)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        invoice_id,
                        alloc["batch_id"],
                        alloc["quantity"],
                        alloc["unit_price"],
                        alloc["line_total"],
                        sale_timestamp,
                    ),
                )
            promo_cart_lines.append(
                {
                    "product_name": selected["product_name"],
                    "category": selected["category"] or "",
                    "quantity": quantity_sold,
                    "line_total": item_line_total,
                }
            )

        active_promos = get_active_promotions_for_date(session_date)
        discount_amount, applied_promos = evaluate_promotions(promo_cart_lines, session_date, active_promos)
        grand_total = round(max(0.0, grand_total - discount_amount), 2)

        paid_amount = round(paid_amount_override, 2) if paid_amount_override is not None else grand_total
        due_amount = round(grand_total - paid_amount, 2)
        if customer_id is None and due_amount > 0.009:
            conn.rollback()
            return render_index(
                error="Walk-in customers must pay the full total. Select or quick-add a customer to record a due balance.",
                status=400,
            )

        conn.execute(
            "UPDATE invoices SET total_amount = ?, paid_amount = ?, due_amount = ?, discount_amount = ?, applied_promotions = ? WHERE id = ?",
            (grand_total, paid_amount, due_amount, discount_amount, json.dumps(applied_promos) if applied_promos else None, invoice_id),
        )
        if customer_id is not None and abs(due_amount) > 0.0001:
            conn.execute(
                "UPDATE customers SET balance = ROUND(balance + ?, 2) WHERE id = ?",
                (due_amount, customer_id),
            )
        conn.commit()

    return redirect(url_for("view_invoice", invoice_id=invoice_id))


@app.route("/api/search_customers", methods=["GET"])
@app.route("/api/customers/search", methods=["GET"])
@login_required
def api_search_customers():
    """Return active customers matching name or phone query from the database in real time."""
    q = request.args.get("q", "").strip()
    if not q:
        return {"customers": []}
    rows = fetch_all_customers(search_query=q, active_only=True)
    results = [
        {
            "id": r["id"],
            "name": r["name"],
            "phone": r["phone"] or "",
            "address": r["address"] or "",
            "balance": round(float(r["balance"] or 0), 2),
        }
        for r in rows[:20]
    ]
    return {"customers": results}


@app.route("/api/customers/quick-add", methods=["POST"])
@login_required
def quick_add_customer():
    """Create a customer from the POS interface and return JSON."""
    data = request.get_json(silent=True) or request.form
    name = (data.get("name") or "").strip()
    phone = (data.get("phone") or "").strip()
    address = (data.get("address") or "").strip()

    if not name:
        return {"error": "Customer name is required."}, 400
    phone_err = validate_phone_number(phone)
    if phone_err:
        return {"error": phone_err}, 400

    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        cur = conn.execute(
            """
            INSERT INTO customers (name, phone, address, balance, created_at)
            VALUES (?, ?, ?, 0, ?)
            """,
            (name, phone or None, address or None, get_server_timestamp()),
        )
        cid = cur.lastrowid
        conn.commit()

    return {"id": cid, "name": name, "phone": phone, "balance": 0.0}, 201


@app.route("/customers", methods=["GET", "POST"])
@login_required
def customers():
    """Render the Customers directory with due/credit balances and purchase summaries."""
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()
        address = request.form.get("address", "").strip()
        if not name:
            return render_template(
                "customers.html",
                customers=fetch_all_customers(),
                search_query="",
                error="Customer name is required.",
            ), 400
        phone_err = validate_phone_number(phone)
        if phone_err:
            return render_template(
                "customers.html",
                customers=fetch_all_customers(),
                search_query="",
                error=phone_err,
            ), 400

        with get_db_connection() as conn:
            ensure_customers_schema(conn)
            conn.execute(
                """
                INSERT INTO customers (name, phone, email, address, balance, created_at)
                VALUES (?, ?, ?, ?, 0, ?)
                """,
                (name, phone or None, email or None, address or None, get_server_timestamp()),
            )
            conn.commit()
        return redirect(url_for("customers"))

    search_query = request.args.get("q", "").strip()
    return render_template(
        "customers.html",
        customers=fetch_all_customers(search_query),
        search_query=search_query,
        error=None,
    )


@app.route("/customers/<int:customer_id>/toggle-active", methods=["POST"])
@login_required
def toggle_customer_active(customer_id: int):
    """Toggle a customer's active/inactive status without deleting the record."""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        customer = conn.execute(
            "SELECT id, COALESCE(is_active, 1) AS is_active FROM customers WHERE id = ?",
            (customer_id,),
        ).fetchone()
        if customer is None:
            abort(404)
        new_status = 0 if customer["is_active"] else 1
        conn.execute("UPDATE customers SET is_active = ? WHERE id = ?", (new_status, customer_id))
        conn.commit()
    return redirect(url_for("customers"))


@app.route("/customers/<int:customer_id>/edit", methods=["POST"])
@login_required
def edit_customer(customer_id: int):
    """Update customer details (name, phone, email, address) from the customer profile page."""
    name = request.form.get("name", "").strip()
    phone = request.form.get("phone", "").strip()
    email = request.form.get("email", "").strip()
    address = request.form.get("address", "").strip()

    if not name:
        return redirect(url_for("customer_profile", customer_id=customer_id, error="Customer name is required."))
    phone_err = validate_phone_number(phone)
    if phone_err:
        return redirect(url_for("customer_profile", customer_id=customer_id, error=phone_err))

    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        customer = conn.execute("SELECT id FROM customers WHERE id = ?", (customer_id,)).fetchone()
        if customer is None:
            abort(404)
        conn.execute(
            "UPDATE customers SET name = ?, phone = ?, email = ?, address = ? WHERE id = ?",
            (name, phone or None, email or None, address or None, customer_id),
        )
        conn.commit()

    return redirect(url_for("customer_profile", customer_id=customer_id, success="Customer details updated."))


@app.route("/customers/<int:customer_id>")
@login_required
def customer_profile(customer_id: int):
    """Display a customer's profile, due/credit balance, and complete purchase history."""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        customer = conn.execute(
            "SELECT * FROM customers WHERE id = ?", (customer_id,)
        ).fetchone()
        if customer is None:
            abort(404)

        invoices = conn.execute(
            """
            SELECT i.id, i.total_amount, i.paid_amount, i.due_amount, i.created_at,
                   GROUP_CONCAT(p.product_name || ' (' || s.quantity_sold || ' ' || p.unit || ')', ', ') AS items_summary
            FROM invoices i
            LEFT JOIN sales s ON s.invoice_id = i.id
            LEFT JOIN products p ON p.id = s.product_id
            WHERE i.customer_id = ?
            GROUP BY i.id
            ORDER BY i.id DESC
            """,
            (customer_id,),
        ).fetchall()

    total_spent = round(sum(float(inv["total_amount"] or 0) for inv in invoices), 2)
    return render_template(
        "customer_profile.html",
        customer=customer,
        invoices=invoices,
        total_spent=total_spent,
        error=request.args.get("error"),
        success=request.args.get("success"),
    )


@app.route("/customers/<int:customer_id>/payment", methods=["POST"])
@login_required
def customer_balance_payment(customer_id: int):
    """Record a payment towards due balance or add store credit for a customer."""
    amount_raw = request.form.get("amount", "").strip()
    try:
        amount = float(amount_raw)
        if not math.isfinite(amount) or amount <= 0:
            raise ValueError
    except ValueError:
        return redirect(url_for("customer_profile", customer_id=customer_id, error="Amount must be a positive number."))

    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        customer = conn.execute("SELECT id, balance FROM customers WHERE id = ?", (customer_id,)).fetchone()
        if customer is None:
            abort(404)

        new_balance = round(float(customer["balance"] or 0) - amount, 2)
        conn.execute("UPDATE customers SET balance = ? WHERE id = ?", (new_balance, customer_id))
        conn.commit()

    return redirect(url_for("customer_profile", customer_id=customer_id, success=f"Recorded payment/credit of ৳{amount:.2f}."))


def ensure_return_condition_schema(conn: sqlite3.Connection) -> None:
    """Add condition column to returns and damaged_stock column to products if missing."""
    ret_cols = {row["name"] for row in conn.execute("PRAGMA table_info(returns)").fetchall()}
    if "condition" not in ret_cols:
        conn.execute("ALTER TABLE returns ADD COLUMN condition TEXT NOT NULL DEFAULT 'Good'")
    prod_cols = {row["name"] for row in conn.execute("PRAGMA table_info(products)").fetchall()}
    if "damaged_stock" not in prod_cols:
        conn.execute("ALTER TABLE products ADD COLUMN damaged_stock REAL NOT NULL DEFAULT 0")


def process_return(
    product_id: int,
    quantity_returned: float,
    original_sales_price: float,
    invoice_id: int | None = None,
    condition: str = "Good",
) -> dict:
    """Process a product return: deduct revenue, route Good to sellable stock or Damaged to damaged_stock, and reverse COGS."""
    session_date, is_closed = get_session_state()
    if is_closed:
        raise ValueError(
            f"Day {session_date} has already been closed. Ask an Admin to start a new day."
        )

    qty = round(float(quantity_returned), 4)
    unit_price = round(float(original_sales_price), 2)
    if not math.isfinite(qty) or qty <= 0:
        raise ValueError("Returned quantity must be greater than 0.")
    if not math.isfinite(unit_price) or unit_price < 0:
        raise ValueError("Original sales price cannot be negative.")

    if condition not in {"Good", "Damaged"}:
        raise ValueError("Return condition must be 'Good' or 'Damaged'.")

    return_timestamp = get_server_timestamp()
    with get_db_connection() as conn:
        ensure_return_condition_schema(conn)
        product = conn.execute(
            """
            SELECT id, product_name, batch_number, purchase_price, current_stock, unit
            FROM products
            WHERE id = ?
            """,
            (product_id,),
        ).fetchone()
        if product is None:
            raise ValueError("Selected product batch was not found.")

        if product["unit"] not in FRACTIONAL_UNITS and not float(qty).is_integer():
            raise ValueError(
                f"Return quantity for {product['product_name']} ({product['unit']}) must be a whole number."
            )

        total_return_amount = round(unit_price * qty, 2)
        reversed_cogs = round(product["purchase_price"] * qty, 2)

        if condition == "Good":
            conn.execute(
                """
                UPDATE products
                SET current_stock = ROUND(current_stock + ?, 4),
                    is_active = CASE
                        WHEN ROUND(current_stock + ?, 4) > 0 THEN 1
                        ELSE is_active
                    END,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
                """,
                (qty, qty, product_id),
            )
        else:
            conn.execute(
                """
                UPDATE products
                SET damaged_stock = ROUND(COALESCE(damaged_stock, 0) + ?, 4),
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
                """,
                (qty, product_id),
            )
        ret_cursor = conn.execute(
            """
            INSERT INTO returns (
                invoice_id,
                product_id,
                quantity_returned,
                original_unit_price,
                total_return_amount,
                condition,
                returned_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (invoice_id, product_id, qty, unit_price, total_return_amount, condition, return_timestamp),
        )
        updated_stock = conn.execute(
            "SELECT current_stock FROM products WHERE id = ?",
            (product_id,),
        ).fetchone()["current_stock"]
        conn.commit()

    return {
        "return_id": ret_cursor.lastrowid,
        "product_id": product_id,
        "batch_number": product["batch_number"],
        "quantity_returned": qty,
        "original_unit_price": unit_price,
        "total_return_amount": total_return_amount,
        "reversed_cogs": reversed_cogs,
        "new_stock": updated_stock,
    }


@app.route("/return", methods=["POST"])
@login_required
def record_return():
    """Handle a product return submission via process_return()."""
    try:
        product_id = int(request.form.get("product_id", ""))
        quantity_returned = float(request.form.get("quantity_returned", ""))
        original_sales_price = float(request.form.get("original_sales_price", ""))
    except ValueError:
        return render_index(error="Please provide valid numeric values for return.", status=400)

    try:
        process_return(product_id, quantity_returned, original_sales_price)
    except ValueError as exc:
        return render_index(error=str(exc), status=400)

    return redirect(url_for("index"))


def _validate_promotion_form(form, today_str: str) -> tuple[dict | None, str | None]:
    """Validate create/edit promotion form data and return parsed dict or error string."""
    name = form.get("name", "").strip()
    promo_type = form.get("promo_type", "").strip()
    discount_type = form.get("discount_type", "").strip()
    discount_val_raw = form.get("discount_value", "").strip()
    min_qty_raw = form.get("min_qty", "1").strip() or "1"
    target_product_name = form.get("target_product_name", "").strip()
    qty_basis = form.get("qty_basis", "total_units").strip() or "total_units"
    if qty_basis not in {"total_units", "distinct_items"}:
        qty_basis = "total_units"
    bundle_products = [x.strip() for x in form.getlist("bundle_products[]") if x.strip()]
    target_category = form.get("target_category", "").strip()
    start_date = form.get("start_date", "").strip() or today_str
    end_date = form.get("end_date", "").strip() or today_str

    if not name:
        return None, "Promotion name is required."
    if promo_type not in {"quantity", "bundle", "category"}:
        return None, "Select a valid promotion rule type."
    if discount_type not in {"percentage", "fixed"}:
        return None, "Select a valid discount type."

    try:
        discount_value = float(discount_val_raw)
        min_qty = float(min_qty_raw)
        if not math.isfinite(discount_value) or discount_value <= 0 or not math.isfinite(min_qty) or min_qty <= 0:
            raise ValueError
        if discount_type == "percentage" and discount_value > 100:
            return None, "Percentage discount cannot exceed 100%."
    except ValueError:
        return None, "Discount value and minimum quantity must be positive numbers."

    try:
        s_dt = date.fromisoformat(start_date)
        e_dt = date.fromisoformat(end_date)
        if e_dt < s_dt:
            return None, "End date cannot be earlier than start date."
    except ValueError:
        return None, "Please provide valid start and end dates."

    if promo_type == "bundle" and len(bundle_products) < 2:
        return None, "Bundle offers require at least 2 selected products."
    if promo_type == "category" and not target_category:
        return None, "Please select a target category for category offers."

    return {
        "name": name,
        "promo_type": promo_type,
        "discount_type": discount_type,
        "discount_value": round(discount_value, 2),
        "min_qty": round(min_qty, 4),
        "target_product_name": (target_product_name or None) if promo_type == "quantity" else None,
        "bundle_products": json.dumps(bundle_products) if promo_type == "bundle" else None,
        "target_category": target_category if promo_type == "category" else None,
        "qty_basis": qty_basis if promo_type == "quantity" else "total_units",
        "start_date": start_date,
        "end_date": end_date,
    }, None


@app.route("/promotions", methods=["GET", "POST"])
@login_required
@admin_required
def promotions():
    """Manage flexible discount and promotion rules (quantity, bundle, category)."""
    today_str = get_today_date()
    all_products = fetch_all_products()
    unique_names: list[str] = []
    seen_lower: set[str] = set()
    for p in all_products:
        pname = (p["product_name"] or "").strip()
        if pname and pname.lower() not in seen_lower:
            seen_lower.add(pname.lower())
            unique_names.append(pname)
    unique_names.sort(key=lambda s: s.lower())

    def _render(form_data=None, error: str | None = None, success: str | None = None, status: int = 200):
        rules = fetch_all_promotions()
        active_now_count = sum(
            1 for r in rules if r["is_active"] and r["start_date"] <= today_str <= r["end_date"]
        )
        return (
            render_template(
                "promotions.html",
                promotions=rules,
                active_now_count=active_now_count,
                product_names=unique_names,
                categories=get_category_names(),
                today_date=today_str,
                form_data=form_data or {},
                error=error,
                success=success,
            ),
            status,
        )

    if request.method == "GET":
        return _render(error=request.args.get("error"), success=request.args.get("success"))

    parsed, err = _validate_promotion_form(request.form, today_str)
    if err or parsed is None:
        return _render(form_data=request.form, error=err, status=400)

    with get_db_connection() as conn:
        ensure_promotions_schema(conn)
        conn.execute(
            """
            INSERT INTO promotions (
                name, promo_type, discount_type, discount_value, min_qty,
                target_product_name, bundle_products, target_category, qty_basis,
                start_date, end_date, is_active, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
            """,
            (
                parsed["name"],
                parsed["promo_type"],
                parsed["discount_type"],
                parsed["discount_value"],
                parsed["min_qty"],
                parsed["target_product_name"],
                parsed["bundle_products"],
                parsed["target_category"],
                parsed["qty_basis"],
                parsed["start_date"],
                parsed["end_date"],
                get_server_timestamp(),
            ),
        )
        conn.commit()

    return redirect(url_for("promotions", success=f"Promotion '{parsed['name']}' created."))


@app.route("/promotions/<int:promo_id>/edit", methods=["POST"])
@login_required
@admin_required
def edit_promotion(promo_id: int):
    """Update an existing promotion rule."""
    today_str = get_today_date()
    parsed, err = _validate_promotion_form(request.form, today_str)
    if err or parsed is None:
        return redirect(url_for("promotions", error=err))

    with get_db_connection() as conn:
        ensure_promotions_schema(conn)
        existing = conn.execute("SELECT id FROM promotions WHERE id = ?", (promo_id,)).fetchone()
        if existing is None:
            abort(404)
        conn.execute(
            """
            UPDATE promotions
            SET name = ?,
                promo_type = ?,
                discount_type = ?,
                discount_value = ?,
                min_qty = ?,
                target_product_name = ?,
                bundle_products = ?,
                target_category = ?,
                qty_basis = ?,
                start_date = ?,
                end_date = ?
            WHERE id = ?
            """,
            (
                parsed["name"],
                parsed["promo_type"],
                parsed["discount_type"],
                parsed["discount_value"],
                parsed["min_qty"],
                parsed["target_product_name"],
                parsed["bundle_products"],
                parsed["target_category"],
                parsed["qty_basis"],
                parsed["start_date"],
                parsed["end_date"],
                promo_id,
            ),
        )
        conn.commit()

    return redirect(url_for("promotions", success=f"Promotion '{parsed['name']}' updated."))


@app.route("/promotions/<int:promo_id>/toggle", methods=["POST"])
@login_required
@admin_required
def toggle_promotion(promo_id: int):
    """Enable or disable a promotion rule."""
    with get_db_connection() as conn:
        ensure_promotions_schema(conn)
        row = conn.execute("SELECT id, is_active FROM promotions WHERE id = ?", (promo_id,)).fetchone()
        if row is None:
            abort(404)
        new_val = 0 if row["is_active"] else 1
        conn.execute("UPDATE promotions SET is_active = ? WHERE id = ?", (new_val, promo_id))
        conn.commit()
    return redirect(url_for("promotions"))


@app.route("/promotions/<int:promo_id>/delete", methods=["POST"])
@login_required
@admin_required
def delete_promotion(promo_id: int):
    """Delete a promotion rule."""
    with get_db_connection() as conn:
        ensure_promotions_schema(conn)
        conn.execute("DELETE FROM promotions WHERE id = ?", (promo_id,))
        conn.commit()
    return redirect(url_for("promotions", success="Promotion rule deleted."))


@app.route("/invoice/<int:invoice_id>")
@login_required
def view_invoice(invoice_id: int):
    """Render a printable invoice/receipt for a recorded sale."""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        invoice = conn.execute(
            """
            SELECT i.id, i.total_amount, i.paid_amount, i.due_amount,
                   COALESCE(i.discount_amount, 0) AS discount_amount, i.applied_promotions,
                   i.created_at, i.customer_id, c.name AS customer_name, c.phone AS customer_phone,
                   c.balance AS customer_balance
            FROM invoices i
            LEFT JOIN customers c ON c.id = i.customer_id
            WHERE i.id = ?
            """,
            (invoice_id,),
        ).fetchone()
        if invoice is None:
            abort(404)

        items = conn.execute(
            """
            SELECT p.product_name, p.batch_number, p.unit, s.quantity_sold, s.unit_price, s.total_amount
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE s.invoice_id = ?
            ORDER BY s.id
            """,
            (invoice_id,),
        ).fetchall()

    applied_promos: list[dict] = []
    if invoice["applied_promotions"]:
        try:
            parsed = json.loads(invoice["applied_promotions"])
            if isinstance(parsed, list):
                applied_promos = parsed
        except (ValueError, TypeError):
            applied_promos = []

    return render_template("invoice.html", invoice=invoice, items=items, applied_promotions=applied_promos)


def fetch_sales_history(
    search_query: str = "",
    filter_date: str = "",
    filter_batch_id: int | None = None,
) -> list[dict]:
    """Fetch past transactions (newest first), optionally filtered by keyword, batch ID, and date."""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        invoices = conn.execute(
            """
            SELECT i.id, i.total_amount, i.created_at, i.customer_id,
                   c.name AS customer_name, c.phone AS customer_phone
            FROM invoices i
            LEFT JOIN customers c ON c.id = i.customer_id
            ORDER BY i.id DESC
            """
        ).fetchall()
        invoice_items_rows = conn.execute(
            """
            SELECT s.id AS sale_id, s.invoice_id, s.product_id, p.product_name, p.batch_number, p.unit,
                   s.quantity_sold, s.unit_price, s.total_amount
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE s.invoice_id IS NOT NULL
            ORDER BY s.id
            """
        ).fetchall()
        returned_rows = conn.execute(
            """
            SELECT invoice_id, product_id,
                   COALESCE(SUM(quantity_returned), 0.0) AS returned_qty,
                   COALESCE(SUM(total_return_amount), 0.0) AS return_amount
            FROM returns
            WHERE invoice_id IS NOT NULL
            GROUP BY invoice_id, product_id
            """
        ).fetchall()
        legacy_sales = conn.execute(
            """
            SELECT s.id, s.product_id, p.product_name, p.batch_number, p.unit,
                   s.quantity_sold, s.unit_price, s.total_amount, s.sold_at
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE s.invoice_id IS NULL
            ORDER BY s.id DESC
            """
        ).fetchall()

    returns_by_key = {
        (r["invoice_id"], r["product_id"]): (
            round(r["returned_qty"], 4),
            round(r["return_amount"], 2),
        )
        for r in returned_rows
    }
    items_by_invoice: dict[int, list[dict]] = {}
    for row in invoice_items_rows:
        ret_qty, ret_amt = returns_by_key.get((row["invoice_id"], row["product_id"]), (0.0, 0.0))
        net_qty = round(max(0.0, row["quantity_sold"] - ret_qty), 4)
        net_amt = round(max(0.0, row["total_amount"] - ret_amt), 2)
        items_by_invoice.setdefault(row["invoice_id"], []).append(
            {
                "sale_id": row["sale_id"],
                "invoice_id": row["invoice_id"],
                "product_id": row["product_id"],
                "product_name": row["product_name"],
                "batch_number": row["batch_number"],
                "unit": row["unit"],
                "quantity_sold": row["quantity_sold"],
                "unit_price": row["unit_price"],
                "total_amount": row["total_amount"],
                "returned_qty": ret_qty,
                "return_amount": ret_amt,
                "net_quantity": net_qty,
                "net_total_amount": net_amt,
            }
        )

    transactions: list[dict] = []
    for inv in invoices:
        inv_items = items_by_invoice.get(inv["id"], [])
        sold_total = sum(item["quantity_sold"] for item in inv_items)
        returned_total = sum(item["returned_qty"] for item in inv_items)
        net_invoice_total = round(sum(item["net_total_amount"] for item in inv_items), 2)
        is_fully_returned = sold_total > 0 and returned_total >= sold_total - 1e-9
        has_partial_return = 0 < returned_total < sold_total - 1e-9
        transactions.append(
            {
                "invoice_id": inv["id"],
                "sale_id": None,
                "date": inv["created_at"],
                "customer_name": inv["customer_name"] or "",
                "customer_phone": inv["customer_phone"] or "",
                "line_items": inv_items,
                "total_amount": net_invoice_total if inv_items else inv["total_amount"],
                "is_returned": is_fully_returned,
                "has_partial_return": has_partial_return,
            }
        )

    for sale in legacy_sales:
        legacy_item = {
            **dict(sale),
            "returned_qty": 0.0,
            "return_amount": 0.0,
            "net_quantity": sale["quantity_sold"],
            "net_total_amount": sale["total_amount"],
        }
        transactions.append(
            {
                "invoice_id": None,
                "sale_id": sale["id"],
                "date": sale["sold_at"],
                "customer_name": "",
                "customer_phone": "",
                "line_items": [legacy_item],
                "total_amount": sale["total_amount"],
                "is_returned": False,
                "has_partial_return": False,
            }
        )

    q_lower = search_query.strip().lower()
    date_prefix = filter_date.strip()

    if date_prefix or q_lower or filter_batch_id is not None:
        filtered: list[dict] = []
        for tx in transactions:
            if date_prefix and not str(tx["date"]).startswith(date_prefix):
                continue

            if filter_batch_id is not None:
                batch_items = [
                    item for item in tx["line_items"] if item["product_id"] == filter_batch_id
                ]
                if not batch_items:
                    continue
                if q_lower:
                    batch_items = [
                        item
                        for item in batch_items
                        if q_lower in item["product_name"].lower()
                        or q_lower in (item["batch_number"] or "").lower()
                    ]
                    if not batch_items:
                        continue
                sold_match = sum(item["quantity_sold"] for item in batch_items)
                ret_match = sum(item["returned_qty"] for item in batch_items)
                tx = {
                    **tx,
                    "line_items": batch_items,
                    "total_amount": round(
                        sum(item["net_total_amount"] for item in batch_items), 2
                    ),
                    "is_returned": sold_match > 0 and ret_match >= sold_match - 1e-9,
                    "has_partial_return": 0 < ret_match < sold_match - 1e-9,
                }
            elif q_lower:
                tx_id = tx["invoice_id"] if tx["invoice_id"] else tx["sale_id"]
                tx_kind = "invoice" if tx["invoice_id"] else "sale"
                tx_candidates = [
                    f"{tx_kind} #{tx_id}",
                    f"{tx_kind} {tx_id}",
                    f"#{tx_id}",
                    str(tx_id),
                ]
                if tx.get("customer_name"):
                    tx_candidates.append(tx["customer_name"].lower())
                if tx.get("customer_phone"):
                    tx_candidates.append(tx["customer_phone"].lower())
                for item in tx["line_items"]:
                    sid = item["sale_id"] if "sale_id" in item.keys() else item["id"]
                    tx_candidates.extend([f"sale #{sid}", f"sale {sid}"])

                tx_match = any(q_lower in cand for cand in tx_candidates)
                matching_items = [
                    item
                    for item in tx["line_items"]
                    if q_lower in item["product_name"].lower()
                    or q_lower in (item["batch_number"] or "").lower()
                ]
                if not tx_match and not matching_items:
                    continue
                if not tx_match and matching_items:
                    sold_match = sum(item["quantity_sold"] for item in matching_items)
                    ret_match = sum(item["returned_qty"] for item in matching_items)
                    tx = {
                        **tx,
                        "line_items": matching_items,
                        "total_amount": round(
                            sum(item["net_total_amount"] for item in matching_items), 2
                        ),
                        "is_returned": sold_match > 0 and ret_match >= sold_match - 1e-9,
                        "has_partial_return": 0 < ret_match < sold_match - 1e-9,
                    }
            filtered.append(tx)
        transactions = filtered

    transactions.sort(key=lambda tx: tx["date"], reverse=True)
    return transactions


def _export_table(
    filename_base: str,
    headers: list[str],
    rows: list[list],
    fmt: str,
    sheet_name: str = "Report",
) -> Response:
    """Build a downloadable CSV or Excel (.xlsx) response from tabular rows."""
    fmt = fmt.lower()
    if fmt == "csv":
        buffer = io.StringIO()
        writer = csv.writer(buffer)
        writer.writerow(headers)
        writer.writerows(rows)
        payload = buffer.getvalue().encode("utf-8-sig")
        return Response(
            payload,
            mimetype="text/csv; charset=utf-8",
            headers={"Content-Disposition": f"attachment; filename={filename_base}.csv"},
        )

    if fmt == "xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        ws.append(headers)
        for row in rows:
            ws.append(row)
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return Response(
            output.getvalue(),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename_base}.xlsx"},
        )

    abort(400)


def _parse_batch_id_arg() -> int | None:
    """Parse optional batch_id query parameter as int, or return None."""
    raw = request.args.get("batch_id", "").strip()
    if not raw:
        return None
    try:
        return int(raw)
    except ValueError:
        return None


@app.route("/sales/returns", methods=["GET", "POST"])
@login_required
def sales_returns():
    """Dedicated Sales Returns module to record and inspect returned items separately from sales history."""
    if request.method == "POST":
        product_id_raw = request.form.get("product_id", "").strip()
        qty_raw = request.form.get("quantity_returned", "").strip()
        price_raw = request.form.get("original_sales_price", "").strip()
        invoice_id_raw = request.form.get("invoice_id", "").strip()

        try:
            product_id = int(product_id_raw)
            quantity_returned = float(qty_raw)
            original_sales_price = float(price_raw)
        except ValueError:
            return redirect(url_for("sales_returns", error="Valid product batch, quantity, and unit price are required."))

        invoice_id: int | None = None
        if invoice_id_raw:
            try:
                invoice_id = int(invoice_id_raw)
            except ValueError:
                return redirect(url_for("sales_returns", error="Invalid invoice number."))

        try:
            result = process_return(
                product_id=product_id,
                quantity_returned=quantity_returned,
                original_sales_price=original_sales_price,
                invoice_id=invoice_id,
            )
        except ValueError as exc:
            return redirect(url_for("sales_returns", error=str(exc)))

        return redirect(
            url_for(
                "sales_returns",
                success=(
                    f"Returned {result['quantity_returned']} unit(s) (Batch: {result['batch_number']}); "
                    f"refunded ৳{result['total_return_amount']:.2f} and restored stock."
                ),
            )
        )

    search_query = request.args.get("q", "").strip()
    filter_date = request.args.get("date", "").strip()
    clauses: list[str] = []
    params: list[object] = []

    if filter_date:
        clauses.append("DATE(r.returned_at) = ?")
        params.append(filter_date)
    if search_query:
        escaped = search_query.lower().replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
        pattern = f"%{escaped}%"
        clauses.append(
            """
            (
                LOWER(p.product_name) LIKE ? ESCAPE '\\'
                OR LOWER(COALESCE(p.batch_number, '')) LIKE ? ESCAPE '\\'
                OR CAST(COALESCE(r.invoice_id, '') AS TEXT) LIKE ? ESCAPE '\\'
                OR LOWER(COALESCE(c.name, '')) LIKE ? ESCAPE '\\'
            )
            """
        )
        params.extend([pattern, pattern, pattern, pattern])

    where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        ensure_return_condition_schema(conn)
        returns_rows = conn.execute(
            f"""
            SELECT r.id, r.invoice_id, r.product_id, r.quantity_returned, r.original_unit_price,
                   r.total_return_amount, COALESCE(r.condition, 'Good') AS condition, r.returned_at,
                   p.product_name, p.batch_number, p.unit,
                   c.name AS customer_name
            FROM returns r
            JOIN products p ON p.id = r.product_id
            LEFT JOIN invoices i ON i.id = r.invoice_id
            LEFT JOIN customers c ON c.id = i.customer_id
            {where_sql}
            ORDER BY r.returned_at DESC, r.id DESC
            """,
            params,
        ).fetchall()
        recent_invoices = conn.execute(
            "SELECT id, total_amount, created_at FROM invoices ORDER BY id DESC LIMIT 30"
        ).fetchall()

    normalized_returns: list[dict] = []
    seen_suggestions: set[str] = set()
    return_suggestions: list[dict] = []
    for r in returns_rows:
        row_dict = dict(r)
        raw_refund = row_dict.get("total_return_amount")
        if raw_refund is None:
            raw_refund = float(row_dict.get("quantity_returned") or 0) * float(
                row_dict.get("original_unit_price") or 0
            )
        row_dict["total_return_amount"] = round(float(raw_refund), 2)
        normalized_returns.append(row_dict)

        pname = (row_dict.get("product_name") or "").strip()
        if pname and f"p:{pname.lower()}" not in seen_suggestions:
            seen_suggestions.add(f"p:{pname.lower()}")
            return_suggestions.append({"value": pname, "label": pname, "meta": "Product"})
        inv_id = row_dict.get("invoice_id")
        if inv_id and f"i:{inv_id}" not in seen_suggestions:
            seen_suggestions.add(f"i:{inv_id}")
            return_suggestions.append({"value": str(inv_id), "label": f"Invoice #{inv_id}", "meta": "Invoice"})
        cname = (row_dict.get("customer_name") or "").strip()
        if cname and f"c:{cname.lower()}" not in seen_suggestions:
            seen_suggestions.add(f"c:{cname.lower()}")
            return_suggestions.append({"value": cname, "label": cname, "meta": "Customer"})

    total_returned_qty = round(sum(float(r["quantity_returned"] or 0) for r in normalized_returns), 4)
    total_refund_amount = round(sum(r["total_return_amount"] for r in normalized_returns), 2)

    return render_template(
        "sales_returns.html",
        returns=normalized_returns,
        products=fetch_all_products(),
        recent_invoices=recent_invoices,
        return_suggestions=return_suggestions,
        total_returned_qty=total_returned_qty,
        total_refund_amount=total_refund_amount,
        search_query=search_query,
        filter_date=filter_date,
        error=request.args.get("error"),
        success=request.args.get("success"),
    )


@app.route("/sales")
@login_required
def sales_history(error: str | None = None, status: int = 200):
    """Render the sales history page with optional keyword, batch ID, and date filtering."""
    search_query = request.args.get("q", "").strip()
    filter_date = request.args.get("date", "").strip()
    filter_batch_id = _parse_batch_id_arg()
    transactions = fetch_sales_history(
        search_query=search_query,
        filter_date=filter_date,
        filter_batch_id=filter_batch_id,
    )
    total_revenue = round(sum(tx["total_amount"] for tx in transactions), 2)
    all_transactions = (
        transactions
        if not (search_query or filter_date or filter_batch_id is not None)
        else fetch_sales_history()
    )
    tx_suggestions = [
        {
            "label": f"Invoice #{tx['invoice_id']}" if tx["invoice_id"] else f"Sale #{tx['sale_id']}",
            "meta": f"{str(tx['date'])[:10]} · ৳{tx['total_amount']:.2f}",
        }
        for tx in all_transactions
    ]
    master_products_map: dict[str, dict] = {}
    for p in fetch_all_products():
        key = p["product_name"].strip().lower()
        if key not in master_products_map:
            master_products_map[key] = {
                "product_name": p["product_name"],
                "category": p["category"],
                "unit": p["unit"],
                "current_stock": float(p["current_stock"]),
            }
        else:
            master_products_map[key]["current_stock"] = round(
                master_products_map[key]["current_stock"] + float(p["current_stock"]), 4
            )

    customer_suggestions = [
        {
            "value": c["name"],
            "label": f"{c['name']}" + (f" ({c['phone']})" if c["phone"] else ""),
            "meta": "Customer",
            "searchText": f"{c['name']} {c['phone'] or ''}".lower(),
        }
        for c in fetch_all_customers(active_only=True)
    ]

    return (
        render_template(
            "sales.html",
            transactions=transactions,
            total_revenue=total_revenue,
            search_query=search_query,
            filter_date=filter_date,
            filter_batch_id=filter_batch_id,
            all_products_json=list(master_products_map.values()),
            tx_suggestions=tx_suggestions,
            customer_suggestions=customer_suggestions,
            error=error,
        ),
        status,
    )


def _fetch_invoice_return_items(invoice_id: int) -> tuple[sqlite3.Row | None, list[dict]]:
    """Load an invoice and its line items with remaining returnable quantities."""
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        invoice = conn.execute(
            """
            SELECT i.id, i.total_amount, i.paid_amount, i.due_amount, i.created_at,
                   i.customer_id, c.name AS customer_name, c.phone AS customer_phone,
                   c.balance AS customer_balance
            FROM invoices i
            LEFT JOIN customers c ON c.id = i.customer_id
            WHERE i.id = ?
            """,
            (invoice_id,),
        ).fetchone()
        if invoice is None:
            return None, []

        sale_rows = conn.execute(
            """
            SELECT s.id AS sale_id, s.product_id, s.quantity_sold, s.unit_price, s.total_amount,
                   p.product_name, p.batch_number, p.unit
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE s.invoice_id = ?
            ORDER BY s.id
            """,
            (invoice_id,),
        ).fetchall()

        ret_rows = conn.execute(
            """
            SELECT product_id, COALESCE(SUM(quantity_returned), 0.0) AS returned_qty
            FROM returns
            WHERE invoice_id = ?
            GROUP BY product_id
            """,
            (invoice_id,),
        ).fetchall()

    returned_by_pid = {r["product_id"]: round(r["returned_qty"], 4) for r in ret_rows}
    items: list[dict] = []
    for row in sale_rows:
        already_ret = returned_by_pid.get(row["product_id"], 0.0)
        remaining = round(max(0.0, row["quantity_sold"] - already_ret), 4)
        items.append(
            {
                "sale_id": row["sale_id"],
                "product_id": row["product_id"],
                "product_name": row["product_name"],
                "batch_number": row["batch_number"],
                "unit": row["unit"],
                "quantity_sold": row["quantity_sold"],
                "unit_price": row["unit_price"],
                "returned_qty": already_ret,
                "remaining_qty": remaining,
            }
        )
    return invoice, items


@app.route("/invoice/<int:invoice_id>/return", methods=["GET", "POST"])
@login_required
def return_invoice(invoice_id: int):
    """Display item-level return selection and process returns for selected items and quantities."""
    invoice, items = _fetch_invoice_return_items(invoice_id)
    if invoice is None:
        abort(404)

    if request.method == "POST":
        selected_ids = request.form.getlist("selected_items")
        if not selected_ids:
            return (
                render_template(
                    "return_invoice.html",
                    invoice=invoice,
                    items=items,
                    fractional_units=sorted(FRACTIONAL_UNITS),
                    error="Please select at least one item to return.",
                ),
                400,
            )

        items_by_sale_id = {str(it["sale_id"]): it for it in items}
        to_return: list[tuple[dict, float, str]] = []

        for sid in selected_ids:
            item = items_by_sale_id.get(sid)
            if item is None:
                return (
                    render_template(
                        "return_invoice.html",
                        invoice=invoice,
                        items=items,
                        fractional_units=sorted(FRACTIONAL_UNITS),
                        error="Invalid item selected.",
                    ),
                    400,
                )

            raw_qty = request.form.get(f"qty_{sid}", "").strip()
            try:
                qty = round(float(raw_qty), 4)
            except ValueError:
                return (
                    render_template(
                        "return_invoice.html",
                        invoice=invoice,
                        items=items,
                        fractional_units=sorted(FRACTIONAL_UNITS),
                        error=f"Please enter a valid return quantity for {item['product_name']}.",
                    ),
                    400,
                )

            if not math.isfinite(qty) or qty <= 0:
                return (
                    render_template(
                        "return_invoice.html",
                        invoice=invoice,
                        items=items,
                        fractional_units=sorted(FRACTIONAL_UNITS),
                        error=f"Return quantity for {item['product_name']} must be greater than 0.",
                    ),
                    400,
                )

            if qty > item["remaining_qty"] + 1e-9:
                return (
                    render_template(
                        "return_invoice.html",
                        invoice=invoice,
                        items=items,
                        fractional_units=sorted(FRACTIONAL_UNITS),
                        error=(
                            f"Cannot return {qty} {item['unit']} of {item['product_name']} "
                            f"(only {item['remaining_qty']} {item['unit']} remaining)."
                        ),
                    ),
                    400,
                )

            cond = request.form.get(f"condition_{sid}", "Good").strip()
            if cond not in {"Good", "Damaged"}:
                return (
                    render_template(
                        "return_invoice.html",
                        invoice=invoice,
                        items=items,
                        fractional_units=sorted(FRACTIONAL_UNITS),
                        error=f"Invalid condition selected for {item['product_name']}.",
                    ),
                    400,
                )

            to_return.append((item, qty, cond))

        try:
            for item, qty, cond in to_return:
                process_return(
                    product_id=item["product_id"],
                    quantity_returned=qty,
                    original_sales_price=item["unit_price"],
                    invoice_id=invoice_id,
                    condition=cond,
                )
        except ValueError as exc:
            return (
                render_template(
                    "return_invoice.html",
                    invoice=invoice,
                    items=items,
                    fractional_units=sorted(FRACTIONAL_UNITS),
                    error=str(exc),
                ),
                400,
            )

        return redirect(url_for("sales_history"))

    return render_template(
        "return_invoice.html",
        invoice=invoice,
        items=items,
        fractional_units=sorted(FRACTIONAL_UNITS),
    )


@app.route("/sales/export/<fmt>")
@login_required
def export_sales_history(fmt: str):
    """Export sales transactions (respecting active filters) as CSV or Excel (.xlsx)."""
    search_query = request.args.get("q", "").strip()
    filter_date = request.args.get("date", "").strip()
    filter_batch_id = _parse_batch_id_arg()
    transactions = fetch_sales_history(
        search_query=search_query,
        filter_date=filter_date,
        filter_batch_id=filter_batch_id,
    )
    headers = [
        "Transaction",
        "Date",
        "Product",
        "Quantity",
        "Unit",
        "Unit Price (BDT)",
        "Line Total (BDT)",
        "Transaction Total (BDT)",
    ]
    rows: list[list] = []
    for tx in transactions:
        tx_label = f"Invoice #{tx['invoice_id']}" if tx["invoice_id"] else f"Sale #{tx['sale_id']}"
        for item in tx["line_items"]:
            rows.append(
                [
                    tx_label,
                    tx["date"],
                    item["product_name"],
                    item["quantity_sold"],
                    item["unit"],
                    round(item["unit_price"], 2),
                    round(item["total_amount"], 2),
                    round(tx["total_amount"], 2),
                ]
            )
    return _export_table("sales_history", headers, rows, fmt, sheet_name="Sales History")


def fetch_financial_summary(
    period: str = "all",
    day: str = "",
    month: str = "",
    search_query: str = "",
) -> tuple[dict, list[dict]]:
    """Compute total revenue, COGS, net profit, and per-product breakdown net of returns."""
    sales_conditions: list[str] = []
    return_conditions: list[str] = []
    sales_params: list = []
    return_params: list = []

    if period == "day" and day:
        sales_conditions.append("DATE(s.sold_at) = ?")
        sales_params.append(day)
        return_conditions.append("DATE(r.returned_at) = ?")
        return_params.append(day)
    elif period == "month" and month:
        sales_conditions.append("strftime('%Y-%m', s.sold_at) = ?")
        sales_params.append(month)
        return_conditions.append("strftime('%Y-%m', r.returned_at) = ?")
        return_params.append(month)

    if search_query:
        q_lower = search_query.strip().lower()
        search_cond = "(LOWER(TRIM(p.product_name)) = ? OR LOWER(TRIM(p.category)) = ?)"
        sales_conditions.append(search_cond)
        sales_params.extend([q_lower, q_lower])
        return_conditions.append(search_cond)
        return_params.extend([q_lower, q_lower])

    sales_where = f"WHERE {' AND '.join(sales_conditions)}" if sales_conditions else ""
    returns_where = f"WHERE {' AND '.join(return_conditions)}" if return_conditions else ""

    with get_db_connection() as conn:
        totals = conn.execute(
            f"""
            SELECT
                COALESCE(SUM(s.total_amount), 0.0) AS total_revenue,
                COALESCE(SUM(s.quantity_sold * p.purchase_price), 0.0) AS total_cogs,
                COALESCE(SUM(s.quantity_sold), 0) AS total_units_sold
            FROM sales s
            JOIN products p ON p.id = s.product_id
            {sales_where}
            """,
            tuple(sales_params),
        ).fetchone()

        ret_totals = conn.execute(
            f"""
            SELECT
                COALESCE(SUM(r.total_return_amount), 0.0) AS return_amount,
                COALESCE(SUM(r.quantity_returned * p.purchase_price), 0.0) AS reversed_cogs,
                COALESCE(SUM(r.quantity_returned), 0) AS returned_units
            FROM returns r
            JOIN products p ON p.id = r.product_id
            {returns_where}
            """,
            tuple(return_params),
        ).fetchone()

        stock_row = conn.execute(
            """
            SELECT
                COUNT(*) AS total_products,
                COALESCE(SUM(current_stock), 0) AS total_stock_units,
                COALESCE(SUM(CASE WHEN current_stock < min_stock_threshold THEN 1 ELSE 0 END), 0) AS low_stock_count,
                COALESCE(SUM(CASE WHEN current_stock <= 0 THEN 1 ELSE 0 END), 0) AS out_of_stock_count
            FROM products
            """
        ).fetchone()

        rows = conn.execute(
            f"""
            SELECT
                p.id,
                p.product_name,
                p.batch_number,
                p.expiry_date,
                p.category,
                p.unit,
                p.current_stock,
                p.min_stock_threshold,
                SUM(s.quantity_sold) AS units_sold,
                SUM(s.total_amount) AS revenue,
                SUM(s.quantity_sold * p.purchase_price) AS cogs
            FROM sales s
            JOIN products p ON p.id = s.product_id
            {sales_where}
            GROUP BY p.id, p.product_name, p.batch_number, p.expiry_date, p.category, p.unit, p.current_stock, p.min_stock_threshold
            ORDER BY (SUM(s.total_amount) - SUM(s.quantity_sold * p.purchase_price)) DESC
            """,
            tuple(sales_params),
        ).fetchall()

        ret_rows = conn.execute(
            f"""
            SELECT
                p.id AS product_id,
                SUM(r.quantity_returned) AS returned_units,
                SUM(r.total_return_amount) AS return_amount,
                SUM(r.quantity_returned * p.purchase_price) AS reversed_cogs
            FROM returns r
            JOIN products p ON p.id = r.product_id
            {returns_where}
            GROUP BY p.id
            """,
            tuple(return_params),
        ).fetchall()

    returns_by_pid = {r["product_id"]: r for r in ret_rows}

    total_revenue = round(totals["total_revenue"] - ret_totals["return_amount"], 2)
    total_cogs = round(totals["total_cogs"] - ret_totals["reversed_cogs"], 2)
    net_profit = round(total_revenue - total_cogs, 2)
    profit_margin = round((net_profit / total_revenue) * 100, 1) if total_revenue > 0 else 0.0

    low_agg, out_agg, prod_map = compute_stock_alerts(fetch_all_products())
    summary = {
        "total_revenue": total_revenue,
        "total_cogs": total_cogs,
        "net_profit": net_profit,
        "profit_margin": profit_margin,
        "total_units_sold": round(totals["total_units_sold"] - ret_totals["returned_units"], 4),
        "total_products": len(prod_map),
        "total_stock_units": stock_row["total_stock_units"],
        "low_stock_count": len(low_agg),
        "out_of_stock_count": len(out_agg),
    }

    breakdown = []
    for row in rows:
        ret = returns_by_pid.get(row["id"])
        rev = round(row["revenue"] - (ret["return_amount"] if ret else 0.0), 2)
        cogs = round(row["cogs"] - (ret["reversed_cogs"] if ret else 0.0), 2)
        units_sold = round(row["units_sold"] - (ret["returned_units"] if ret else 0.0), 4)
        breakdown.append(
            {
                "product_name": row["product_name"],
                "batch_number": row["batch_number"],
                "expiry_date": row["expiry_date"],
                "category": row["category"],
                "unit": row["unit"],
                "current_stock": row["current_stock"],
                "min_stock_threshold": row["min_stock_threshold"],
                "units_sold": units_sold,
                "revenue": rev,
                "cogs": cogs,
                "net_profit": round(rev - cogs, 2),
            }
        )

    return summary, breakdown


@app.route("/dashboard")
@login_required
@admin_required
def dashboard():
    """Render the financial summary dashboard (revenue, COGS, and net profit)."""
    today_str = get_today_date()
    period = request.args.get("period", "all").strip().lower()
    if period not in ("all", "day", "month"):
        period = "all"

    selected_day = request.args.get("day", today_str).strip() or today_str
    selected_month = request.args.get("month", today_str[:7]).strip() or today_str[:7]
    search_query = request.args.get("q", "").strip()

    summary, breakdown = fetch_financial_summary(
        period=period,
        day=selected_day,
        month=selected_month,
        search_query=search_query,
    )

    all_products = fetch_all_products()
    expiring_products, _ = compute_expiry_alerts(all_products)
    recent_transactions = fetch_sales_history()[:5]

    # Build daily sales series for Sales Overview chart and fetch customer count
    with get_db_connection() as conn:
        ensure_customers_schema(conn)
        total_customers = conn.execute("SELECT COUNT(*) FROM customers").fetchone()[0]
        daily_sales_rows = conn.execute(
            """
            SELECT DATE(sold_at) AS day, COALESCE(SUM(total_amount), 0.0) AS rev
            FROM sales
            GROUP BY DATE(sold_at)
            ORDER BY day ASC
            LIMIT 14
            """
        ).fetchall()
        daily_ret_rows = conn.execute(
            """
            SELECT DATE(returned_at) AS day, COALESCE(SUM(total_return_amount), 0.0) AS ret
            FROM returns
            GROUP BY DATE(returned_at)
            """
        ).fetchall()
    ret_by_day = {r["day"]: r["ret"] for r in daily_ret_rows}
    sales_series = [
        {"date": r["day"], "amount": round(max(0.0, r["rev"] - ret_by_day.get(r["day"], 0.0)), 2)}
        for r in daily_sales_rows
    ]

    # Build category share for Popular Categories doughnut chart
    cat_totals: dict[str, float] = {}
    for item in breakdown:
        cat_totals[item["category"]] = round(cat_totals.get(item["category"], 0.0) + max(0.0, item["revenue"]), 2)
    if not cat_totals:
        for p in all_products:
            cat_totals[p["category"]] = cat_totals.get(p["category"], 0.0) + 1.0
    grand_cat = sum(cat_totals.values())
    sorted_cats = sorted(cat_totals.items(), key=lambda kv: kv[1], reverse=True)[:5]
    category_breakdown = [
        {
            "category": cat,
            "value": val,
            "pct": round((val / grand_cat) * 100) if grand_cat > 0 else 0,
        }
        for cat, val in sorted_cats
    ]

    now_local = datetime.now()
    return render_template(
        "dashboard.html",
        summary=summary,
        breakdown=breakdown,
        recent_transactions=recent_transactions,
        sales_series=sales_series,
        category_breakdown=category_breakdown,
        total_customers=total_customers,
        expiring_count=len(expiring_products),
        period=period,
        selected_day=selected_day,
        selected_month=selected_month,
        search_query=search_query,
        all_products_json=[dict(p) for p in all_products],
        display_date=now_local.strftime("%b %d, %Y"),
        display_weekday=now_local.strftime("%A"),
    )


@app.route("/closing", methods=["GET", "POST"])
@login_required
@admin_required
def daily_closing():
    """Manage daily closings, prevent backdated edits, and list closed-day reports."""
    active_date, is_closed = get_session_state()
    max_closable = max(active_date, get_today_date())
    error = None

    if request.method == "POST":
        closing_date = request.form.get("closing_date", active_date).strip()
        try:
            parsed_date = date.fromisoformat(closing_date)
        except ValueError:
            error = "Please provide a valid date (YYYY-MM-DD)."
        else:
            if parsed_date > date.fromisoformat(max_closable):
                error = "Cannot close a future date."
            elif is_date_closed(closing_date):
                error = f"Date {closing_date} has already been closed and cannot be modified."
            else:
                summary = compute_day_summary(closing_date)
                with get_db_connection() as conn:
                    conn.execute(
                        """
                        INSERT INTO daily_closings (
                            closing_date,
                            total_transactions,
                            total_units_sold,
                            total_revenue,
                            total_cogs,
                            net_profit,
                            total_stock_units,
                            low_stock_count,
                            closed_by
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            summary["closing_date"],
                            summary["total_transactions"],
                            summary["total_units_sold"],
                            summary["total_revenue"],
                            summary["total_cogs"],
                            summary["net_profit"],
                            summary["total_stock_units"],
                            summary["low_stock_count"],
                            session.get("username", "admin"),
                        ),
                    )
                    conn.execute(
                        """
                        UPDATE sales_sessions
                        SET status = 'closed', closed_at = CURRENT_TIMESTAMP
                        WHERE session_date = ? AND status = 'open'
                        """,
                        (closing_date,),
                    )
                    conn.commit()
                return redirect(url_for("closing_report", closing_date=closing_date))

    with get_db_connection() as conn:
        closings = conn.execute(
            """
            SELECT id, closing_date, total_transactions, total_units_sold, total_revenue,
                   total_cogs, net_profit, total_stock_units, low_stock_count, closed_by, closed_at
            FROM daily_closings
            ORDER BY closing_date DESC
            """
        ).fetchall()

    today_str = get_today_date()
    today_closed = is_date_closed(today_str)
    today_summary = compute_day_summary(today_str)
    return (
        render_template(
            "closing.html",
            today_date=today_str,
            today_closed=today_closed,
            today_summary=today_summary,
            closings=closings,
            error=error,
        ),
        400 if error else 200,
    )


@app.route("/closing/start-new-day", methods=["POST"])
@login_required
@admin_required
def start_new_day():
    """Manually open a new sales session for the next unclosed date."""
    active_date, is_closed = get_session_state()
    if is_closed:
        with get_db_connection() as conn:
            row = conn.execute("SELECT MAX(closing_date) AS max_date FROM daily_closings").fetchone()
            base_str = row["max_date"] if row and row["max_date"] else active_date
            candidate = max(date.fromisoformat(base_str), date.fromisoformat(active_date)) + timedelta(days=1)
            while is_date_closed(candidate.isoformat()):
                candidate += timedelta(days=1)
            conn.execute(
                "INSERT INTO sales_sessions (session_date, status, started_by) VALUES (?, 'open', ?)",
                (candidate.isoformat(), session.get("username", "admin")),
            )
            conn.commit()
    return redirect(url_for("index"))


@app.route("/closing/<closing_date>")
@login_required
@admin_required
def closing_report(closing_date: str):
    """Render the finalized summary report of a closed day's sales and stock."""
    with get_db_connection() as conn:
        closing = conn.execute(
            """
            SELECT id, closing_date, total_transactions, total_units_sold, total_revenue,
                   total_cogs, net_profit, total_stock_units, low_stock_count, closed_by, closed_at
            FROM daily_closings
            WHERE closing_date = ?
            """,
            (closing_date,),
        ).fetchone()
        if closing is None:
            abort(404)

        items_sold = conn.execute(
            """
            SELECT p.product_name, p.category, p.unit,
                   SUM(s.quantity_sold) AS quantity_sold,
                   SUM(s.total_amount) AS revenue,
                   SUM(s.quantity_sold * p.purchase_price) AS cogs
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE DATE(s.sold_at) = ?
            GROUP BY p.id, p.product_name, p.category, p.unit
            ORDER BY revenue DESC
            """,
            (closing_date,),
        ).fetchall()

        low_stock_items = conn.execute(
            """
            SELECT product_name, category, current_stock, min_stock_threshold, unit
            FROM products
            WHERE current_stock < min_stock_threshold
            ORDER BY current_stock ASC, product_name ASC
            """
        ).fetchall()

    return render_template(
        "closing_report.html",
        closing=closing,
        items_sold=items_sold,
        low_stock_items=low_stock_items,
    )


@app.route("/closing/<closing_date>/export/<fmt>")
@login_required
@admin_required
def export_closing_report(closing_date: str, fmt: str):
    """Export a finalized daily closing report as CSV or Excel (.xlsx)."""
    with get_db_connection() as conn:
        closing = conn.execute(
            """
            SELECT closing_date, total_transactions, total_units_sold, total_revenue,
                   total_cogs, net_profit, total_stock_units, low_stock_count, closed_by, closed_at
            FROM daily_closings
            WHERE closing_date = ?
            """,
            (closing_date,),
        ).fetchone()
        if closing is None:
            abort(404)

        items_sold = conn.execute(
            """
            SELECT p.product_name, p.category, p.unit,
                   SUM(s.quantity_sold) AS quantity_sold,
                   SUM(s.total_amount) AS revenue,
                   SUM(s.quantity_sold * p.purchase_price) AS cogs
            FROM sales s
            JOIN products p ON p.id = s.product_id
            WHERE DATE(s.sold_at) = ?
            GROUP BY p.id, p.product_name, p.category, p.unit
            ORDER BY revenue DESC
            """,
            (closing_date,),
        ).fetchall()

    headers = [
        "Product",
        "Category",
        "Quantity Sold",
        "Unit",
        "Revenue (BDT)",
        "COGS (BDT)",
        "Net Profit (BDT)",
    ]
    rows: list[list] = []
    for item in items_sold:
        rev = round(item["revenue"], 2)
        cogs = round(item["cogs"], 2)
        rows.append(
            [
                item["product_name"],
                item["category"],
                item["quantity_sold"],
                item["unit"],
                rev,
                cogs,
                round(rev - cogs, 2),
            ]
        )

    rows.append([])
    rows.append(["SUMMARY", "Closing Date", closing["closing_date"], "", "", "", ""])
    rows.append(["SUMMARY", "Closed By", closing["closed_by"], "", "", "", ""])
    rows.append(["SUMMARY", "Transactions", closing["total_transactions"], "", "", "", ""])
    rows.append(["SUMMARY", "Units Sold", closing["total_units_sold"], "", "", "", ""])
    rows.append(["SUMMARY", "Total Revenue (BDT)", round(closing["total_revenue"], 2), "", "", "", ""])
    rows.append(["SUMMARY", "Total COGS (BDT)", round(closing["total_cogs"], 2), "", "", "", ""])
    rows.append(["SUMMARY", "Net Profit (BDT)", round(closing["net_profit"], 2), "", "", "", ""])
    rows.append(["SUMMARY", "Stock Units On Hand", closing["total_stock_units"], "", "", "", ""])
    rows.append(["SUMMARY", "Low Stock Items", closing["low_stock_count"], "", "", "", ""])

    return _export_table(
        f"daily_closing_{closing_date}",
        headers,
        rows,
        fmt,
        sheet_name=f"Closing {closing_date}",
    )


@app.route("/delete/<int:product_id>", methods=["POST"])
@login_required
@admin_required
def delete_product(product_id: int):
    """Delete a product by ID unless it appears in a finalized daily closing."""
    next_target = "products" if request.form.get("next") == "products" else "index"
    with get_db_connection() as conn:
        locked = conn.execute(
            """
            SELECT 1
            FROM sales s
            WHERE s.product_id = ?
              AND DATE(s.sold_at) IN (SELECT closing_date FROM daily_closings)
            LIMIT 1
            """,
            (product_id,),
        ).fetchone()
        if locked is not None:
            err_msg = "Cannot delete a product with sales in a finalized daily closing."
            if next_target == "products":
                return render_products(error=err_msg, status=400)
            return render_index(error=err_msg, status=400)

        conn.execute("DELETE FROM products WHERE id = ?", (product_id,))
        conn.commit()
    return redirect(url_for(next_target))


if __name__ == "__main__":
   app.run(host='0.0.0.0', debug=True)
#my change
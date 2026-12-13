"""
SQLite Database Layer for Delivery Dispatch & Proof-of-Delivery Manager.

Handles schema creation, foreign-key enforcement, input validation,
CRUD operations, fair workload-based rider assignment, delivery tracking,
analytics queries, Excel import helpers, and sample demonstration data.
"""

from __future__ import annotations

import os
import re
import sqlite3
import hashlib
import secrets
from contextlib import contextmanager
from datetime import datetime, timedelta
from io import BytesIO
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "delivery_manager.db")

ORDER_STATUSES = ("Pending", "Assigned", "Pickup", "In Transit", "Delivered", "Failed")
TRACKING_STATUSES = ("Pickup", "In Transit", "Delivered", "Failed")
RIDER_AVAILABILITIES = ("Available", "Unavailable")
ACTIVE_WORKLOAD_STATUSES = ("Assigned", "Pickup", "In Transit")


class ValidationError(ValueError):
    """Raised when user input or business rules fail validation."""

def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    password_hash = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        200000
    )
    return salt.hex() + "$" + password_hash.hex()


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        salt_hex, hash_hex = stored_hash.split("$")
        salt = bytes.fromhex(salt_hex)
        expected_hash = bytes.fromhex(hash_hex)

        actual_hash = hashlib.pbkdf2_hmac(
            "sha256",
            password.encode("utf-8"),
            salt,
            200000
        )
        return secrets.compare_digest(actual_hash, expected_hash)
    except (ValueError, TypeError):
        return False
def _now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _clean_text(value: Any, field_name: str, required: bool = True, max_len: int = 255) -> str:
    text = "" if value is None else str(value).strip()
    if required and not text:
        raise ValidationError(f"{field_name} cannot be empty.")
    if len(text) > max_len:
        raise ValidationError(f"{field_name} must be at most {max_len} characters.")
    return text


def _validate_phone(phone: Any) -> str:
    raw = _clean_text(phone, "Phone number", required=True, max_len=25)
    digits = re.sub(r"\D", "", raw)
    if len(digits) < 7 or len(digits) > 15:
        raise ValidationError("Phone number must contain between 7 and 15 digits.")
    return raw


def _validate_id(identifier: Any, field_name: str) -> str:
    cleaned = _clean_text(identifier, field_name, required=True, max_len=40).upper()
    if not re.match(r"^[A-Z0-9][A-Z0-9_-]*$", cleaned):
        raise ValidationError(
            f"{field_name} can only contain letters, numbers, hyphens (-), and underscores (_)."
        )
    return cleaned


def _validate_datetime_str(dt_str: Any, field_name: str) -> str:
    raw = _clean_text(dt_str, field_name, required=True, max_len=30)
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            parsed = datetime.strptime(raw, fmt)
            return parsed.strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            continue
    raise ValidationError(f"{field_name} must be a valid date/time (YYYY-MM-DD HH:MM:SS).")


@contextmanager
def get_connection(db_path: str = DB_PATH):
    """Provide a SQLite connection with foreign keys enabled and row factory set."""
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
def create_user_account(username, password, role, rider_id=None):
    with get_connection() as conn:
        conn.execute(
            """
            INSERT INTO user_accounts
            (username, password_hash, role, rider_id)
            VALUES (?, ?, ?, ?)
            """,
            (username, hash_password(password), role, rider_id)
        )


def authenticate_user(username, password):
    with get_connection() as conn:
        account = conn.execute(
            "SELECT * FROM user_accounts WHERE username = ?",
            (username,)
        ).fetchone()

    if account and verify_password(password, account["password_hash"]):
        return dict(account)

    return None

def init_db(db_path: str = DB_PATH, seed: bool = True) -> None:
    """Create database tables if they do not exist and optionally seed sample data."""
    with get_connection(db_path) as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS zones (
                zone_id TEXT PRIMARY KEY,
                zone_name TEXT NOT NULL UNIQUE,
                description TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS customers (
                customer_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                phone TEXT NOT NULL UNIQUE,
                address TEXT NOT NULL,
                zone_id TEXT REFERENCES zones(zone_id) ON UPDATE CASCADE ON DELETE SET NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS riders (
                rider_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                phone TEXT NOT NULL UNIQUE,
                availability TEXT NOT NULL DEFAULT 'Available'
                    CHECK (availability IN ('Available', 'Unavailable')),
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS orders (
                order_id TEXT PRIMARY KEY,
                customer_id TEXT NOT NULL REFERENCES customers(customer_id)
                    ON UPDATE CASCADE ON DELETE RESTRICT,
                zone_id TEXT NOT NULL REFERENCES zones(zone_id)
                    ON UPDATE CASCADE ON DELETE RESTRICT,
                delivery_address TEXT NOT NULL,
                order_date TEXT NOT NULL,
                expected_delivery_time TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pending'
                    CHECK (status IN ('Pending', 'Assigned', 'Pickup', 'In Transit', 'Delivered', 'Failed')),
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS delivery_assignments (
                assignment_id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_id TEXT NOT NULL UNIQUE REFERENCES orders(order_id)
                    ON UPDATE CASCADE ON DELETE CASCADE,
                rider_id TEXT NOT NULL REFERENCES riders(rider_id)
                    ON UPDATE CASCADE ON DELETE RESTRICT,
                assigned_at TEXT NOT NULL,
                pickup_time TEXT,
                in_transit_time TEXT,
                delivery_status TEXT NOT NULL DEFAULT 'Assigned'
                    CHECK (delivery_status IN ('Assigned', 'Pickup', 'In Transit', 'Delivered', 'Failed')),
                attempt_notes TEXT NOT NULL DEFAULT '',
                pod_reference TEXT NOT NULL DEFAULT '',
                delivered_at TEXT,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS delivery_tracking_history (
                history_id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_id TEXT NOT NULL REFERENCES orders(order_id)
                    ON UPDATE CASCADE ON DELETE CASCADE,
                rider_id TEXT REFERENCES riders(rider_id)
                    ON UPDATE CASCADE ON DELETE SET NULL,
                status TEXT NOT NULL,
                notes TEXT NOT NULL DEFAULT '',
                pod_reference TEXT NOT NULL DEFAULT '',
                event_time TEXT NOT NULL
                            );

            CREATE TABLE IF NOT EXISTS user_accounts (
                username TEXT PRIMARY KEY,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK (role IN ('admin', 'rider')),
                rider_id TEXT UNIQUE REFERENCES riders(rider_id)
                    ON UPDATE CASCADE ON DELETE CASCADE
            );
            """
        )

    if seed:
        seed_sample_data(db_path=db_path)


def _next_prefixed_id(conn: sqlite3.Connection, table: str, column: str, prefix: str, width: int = 3) -> str:
    rows = conn.execute(f"SELECT {column} FROM {table} WHERE {column} LIKE ?", (f"{prefix}%",)).fetchall()
    max_num = 0
    for row in rows:
        val = str(row[0])
        match = re.search(rf"^{re.escape(prefix)}(\d+)$", val)
        if match:
            max_num = max(max_num, int(match.group(1)))
    return f"{prefix}{max_num + 1:0{width}d}"


def generate_zone_id(db_path: str = DB_PATH) -> str:
    with get_connection(db_path) as conn:
        return _next_prefixed_id(conn, "zones", "zone_id", "ZN-", 3)


def generate_customer_id(db_path: str = DB_PATH) -> str:
    with get_connection(db_path) as conn:
        return _next_prefixed_id(conn, "customers", "customer_id", "CUST-", 3)


def generate_rider_id(db_path: str = DB_PATH) -> str:
    with get_connection(db_path) as conn:
        return _next_prefixed_id(conn, "riders", "rider_id", "RDR-", 3)


def generate_order_id(db_path: str = DB_PATH) -> str:
    today_tag = datetime.now().strftime("%Y%m%d")
    prefix = f"ORD-{today_tag}-"
    with get_connection(db_path) as conn:
        return _next_prefixed_id(conn, "orders", "order_id", prefix, 4)


def seed_sample_data(db_path: str = DB_PATH, force_reset: bool = False) -> bool:
    """Populate realistic demonstration data if empty, or reset when force_reset=True."""
    with get_connection(db_path) as conn:
        if force_reset:
            conn.executescript(
                """
                DELETE FROM delivery_tracking_history;
                DELETE FROM delivery_assignments;
                DELETE FROM orders;
                DELETE FROM riders;
                DELETE FROM customers;
                DELETE FROM zones;
                """
            )

        existing_zones = conn.execute("SELECT COUNT(*) FROM zones").fetchone()[0]
        if existing_zones > 0:
            return False

        now = datetime.now().replace(minute=0, second=0, microsecond=0)
        created = now.strftime("%Y-%m-%d %H:%M:%S")

        zones = [
            ("ZN-001", "Central Business District", "Downtown offices and commercial towers", created),
            ("ZN-002", "North Metro", "Residential apartments and north ring road", created),
            ("ZN-003", "South Tech Park", "IT campus and innovation corridor", created),
            ("ZN-004", "East Suburbs", "Eastern townships and retail hubs", created),
            ("ZN-005", "West Riverside", "Logistics park and riverside estates", created),
        ]
        conn.executemany(
            "INSERT INTO zones (zone_id, zone_name, description, created_at) VALUES (?, ?, ?, ?)",
            zones,
        )

        customers = [
            ("CUST-001", "Aarav Sharma", "+91-9876543210", "14 MG Road, Suite 302", "ZN-001", created),
            ("CUST-002", "Priya Nair", "+91-9876543211", "42 Lakeview Residency, Sector 4", "ZN-002", created),
            ("CUST-003", "Rohan Verma", "+91-9876543212", "Tower B, Cyber Greens Tech Park", "ZN-003", created),
            ("CUST-004", "Sneha Iyer", "+91-9876543213", "88 Oakwood Avenue, East Enclave", "ZN-004", created),
            ("CUST-005", "Vikram Malhotra", "+91-9876543214", "19 Riverfront Villas, West Gate", "ZN-005", created),
            ("CUST-006", "Ananya Patel", "+91-9876543215", "205 Commerce Plaza, Central Square", "ZN-001", created),
            ("CUST-007", "Karthik Reddy", "+91-9876543216", "71 Maple Heights, North Extension", "ZN-002", created),
            ("CUST-008", "Meera Krishnan", "+91-9876543217", "12 Innovation Hub, Phase 2", "ZN-003", created),
        ]
        conn.executemany(
            "INSERT INTO customers (customer_id, name, phone, address, zone_id, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            customers,
        )

        riders = [
            ("RDR-001", "Arjun Das", "+91-9123456701", "Available", created),
            ("RDR-002", "Deepak Kumar", "+91-9123456702", "Available", created),
            ("RDR-003", "Suresh Babu", "+91-9123456703", "Available", created),
            ("RDR-004", "Manoj Tiwari", "+91-9123456704", "Available", created),
            ("RDR-005", "Nitin Joshi", "+91-9123456705", "Unavailable", created),
        ]
        conn.executemany(
            "INSERT INTO riders (rider_id, name, phone, availability, created_at) VALUES (?, ?, ?, ?, ?)",
            riders,
        )

        def dt_str(day_offset: int, hour: int, minute: int = 0) -> str:
            target = (now + timedelta(days=day_offset)).replace(hour=hour, minute=minute, second=0)
            return target.strftime("%Y-%m-%d %H:%M:%S")

        def d_str(day_offset: int) -> str:
            return (now + timedelta(days=day_offset)).strftime("%Y-%m-%d")

        tag = now.strftime("%Y%m%d")
        orders = [
            (f"ORD-{tag}-0001", "CUST-001", "ZN-001", "14 MG Road, Suite 302", d_str(-3), dt_str(-3, 14, 0), "Delivered", dt_str(-3, 9, 30), dt_str(-3, 13, 40)),
            (f"ORD-{tag}-0002", "CUST-002", "ZN-002", "42 Lakeview Residency, Sector 4", d_str(-3), dt_str(-3, 16, 0), "Delivered", dt_str(-3, 10, 0), dt_str(-3, 16, 45)),
            (f"ORD-{tag}-0003", "CUST-003", "ZN-003", "Tower B, Cyber Greens Tech Park", d_str(-2), dt_str(-2, 15, 0), "Failed", dt_str(-2, 10, 15), dt_str(-2, 15, 20)),
            (f"ORD-{tag}-0004", "CUST-004", "ZN-004", "88 Oakwood Avenue, East Enclave", d_str(-2), dt_str(-2, 18, 0), "Delivered", dt_str(-2, 11, 0), dt_str(-2, 17, 25)),
            (f"ORD-{tag}-0005", "CUST-005", "ZN-005", "19 Riverfront Villas, West Gate", d_str(-1), dt_str(-1, 13, 0), "Delivered", dt_str(-1, 8, 45), dt_str(-1, 12, 50)),
            (f"ORD-{tag}-0006", "CUST-006", "ZN-001", "205 Commerce Plaza, Central Square", d_str(-1), dt_str(-1, 15, 30), "Delivered", dt_str(-1, 9, 20), dt_str(-1, 16, 15)),
            (f"ORD-{tag}-0007", "CUST-007", "ZN-002", "71 Maple Heights, North Extension", d_str(-1), dt_str(-1, 17, 0), "Failed", dt_str(-1, 11, 10), dt_str(-1, 17, 10)),
            (f"ORD-{tag}-0008", "CUST-008", "ZN-003", "12 Innovation Hub, Phase 2", d_str(0), (now + timedelta(hours=2)).strftime("%Y-%m-%d %H:%M:%S"), "In Transit", (now - timedelta(hours=2)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(minutes=30)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0009", "CUST-001", "ZN-001", "14 MG Road, Suite 302", d_str(0), (now - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S"), "In Transit", (now - timedelta(hours=4)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0010", "CUST-003", "ZN-003", "Tower B, Cyber Greens Tech Park", d_str(0), (now + timedelta(hours=3)).strftime("%Y-%m-%d %H:%M:%S"), "Pickup", (now - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(minutes=20)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0011", "CUST-004", "ZN-004", "88 Oakwood Avenue, East Enclave", d_str(0), (now + timedelta(hours=4)).strftime("%Y-%m-%d %H:%M:%S"), "Assigned", (now - timedelta(minutes=45)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(minutes=15)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0012", "CUST-002", "ZN-002", "42 Lakeview Residency, Sector 4", d_str(0), (now + timedelta(hours=5)).strftime("%Y-%m-%d %H:%M:%S"), "Pending", now.strftime("%Y-%m-%d %H:%M:%S"), now.strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0013", "CUST-005", "ZN-005", "19 Riverfront Villas, West Gate", d_str(0), (now - timedelta(minutes=30)).strftime("%Y-%m-%d %H:%M:%S"), "Pending", (now - timedelta(hours=3)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(hours=3)).strftime("%Y-%m-%d %H:%M:%S")),
        ]
        conn.executemany(
            """
            INSERT INTO orders (
                order_id, customer_id, zone_id, delivery_address,
                order_date, expected_delivery_time, status, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            orders,
        )

        assignments = [
            (f"ORD-{tag}-0001", "RDR-001", dt_str(-3, 9, 45), dt_str(-3, 10, 15), dt_str(-3, 11, 0), "Delivered", "Handed over at reception desk.", "POD-1001-RECP", dt_str(-3, 13, 40), dt_str(-3, 13, 40)),
            (f"ORD-{tag}-0002", "RDR-002", dt_str(-3, 10, 20), dt_str(-3, 11, 0), dt_str(-3, 12, 30), "Delivered", "Delayed due to heavy rain on ring road.", "POD-1002-OTP88", dt_str(-3, 16, 45), dt_str(-3, 16, 45)),
            (f"ORD-{tag}-0003", "RDR-003", dt_str(-2, 10, 30), dt_str(-2, 11, 15), dt_str(-2, 13, 0), "Failed", "Recipient unavailable; security denied gate entry.", "", dt_str(-2, 15, 20), dt_str(-2, 15, 20)),
            (f"ORD-{tag}-0004", "RDR-004", dt_str(-2, 11, 20), dt_str(-2, 12, 0), dt_str(-2, 14, 0), "Delivered", "Signed by customer at main entrance.", "POD-1004-SIGN", dt_str(-2, 17, 25), dt_str(-2, 17, 25)),
            (f"ORD-{tag}-0005", "RDR-001", dt_str(-1, 9, 0), dt_str(-1, 9, 40), dt_str(-1, 10, 45), "Delivered", "Left with security per customer instruction.", "POD-1005-SEC", dt_str(-1, 12, 50), dt_str(-1, 12, 50)),
            (f"ORD-{tag}-0006", "RDR-002", dt_str(-1, 9, 30), dt_str(-1, 10, 30), dt_str(-1, 13, 15), "Delivered", "Traffic congestion near Central Square; delivered safely.", "POD-1006-OTP42", dt_str(-1, 16, 15), dt_str(-1, 16, 15)),
            (f"ORD-{tag}-0007", "RDR-003", dt_str(-1, 11, 30), dt_str(-1, 12, 15), dt_str(-1, 14, 30), "Failed", "Incorrect apartment block; phone unreachable.", "", dt_str(-1, 17, 10), dt_str(-1, 17, 10)),
            (f"ORD-{tag}-0008", "RDR-001", (now - timedelta(hours=1, minutes=45)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(minutes=30)).strftime("%Y-%m-%d %H:%M:%S"), "In Transit", "Rider en route via Phase 2 gate.", "", None, (now - timedelta(minutes=30)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0009", "RDR-002", (now - timedelta(hours=3, minutes=45)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(hours=2, minutes=30)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S"), "In Transit", "Stuck in midday CBD traffic.", "", None, (now - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0010", "RDR-003", (now - timedelta(minutes=45)).strftime("%Y-%m-%d %H:%M:%S"), (now - timedelta(minutes=20)).strftime("%Y-%m-%d %H:%M:%S"), None, "Pickup", "Parcel scanned at dispatch hub.", "", None, (now - timedelta(minutes=20)).strftime("%Y-%m-%d %H:%M:%S")),
            (f"ORD-{tag}-0011", "RDR-004", (now - timedelta(minutes=15)).strftime("%Y-%m-%d %H:%M:%S"), None, None, "Assigned", "Assigned via fair workload dispatcher.", "", None, (now - timedelta(minutes=15)).strftime("%Y-%m-%d %H:%M:%S")),
        ]
        conn.executemany(
            """
            INSERT INTO delivery_assignments (
                order_id, rider_id, assigned_at, pickup_time, in_transit_time,
                delivery_status, attempt_notes, pod_reference, delivered_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            assignments,
        )

        history_rows = []
        for a in assignments:
            order_id, rider_id, assigned_at, pickup_time, in_transit_time, status, notes, pod_ref, delivered_at, updated_at = a
            history_rows.append((order_id, rider_id, "Assigned", "Order dispatched to rider.", "", assigned_at))
            if pickup_time:
                history_rows.append((order_id, rider_id, "Pickup", "Package picked up from hub.", "", pickup_time))
            if in_transit_time:
                history_rows.append((order_id, rider_id, "In Transit", "Out for delivery.", "", in_transit_time))
            if status in ("Delivered", "Failed") and delivered_at:
                history_rows.append((order_id, rider_id, status, notes, pod_ref, delivered_at))

        conn.executemany(
            """
            INSERT INTO delivery_tracking_history (
                order_id, rider_id, status, notes, pod_reference, event_time
            ) VALUES (?, ?, ?, ?, ?, ?)
            """,
            history_rows,
        )
    return True


# ---------------------------------------------------------------------------
# ZONE OPERATIONS
# ---------------------------------------------------------------------------

def add_zone(zone_id: str, zone_name: str, description: str = "", db_path: str = DB_PATH) -> str:
    zid = _validate_id(zone_id, "Zone ID")
    zname = _clean_text(zone_name, "Zone Name", required=True, max_len=100)
    desc = _clean_text(description, "Description", required=False, max_len=300)

    with get_connection(db_path) as conn:
        dup_id = conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone()
        if dup_id:
            raise ValidationError(f"Zone ID '{zid}' already exists.")
        dup_name = conn.execute("SELECT 1 FROM zones WHERE LOWER(zone_name) = LOWER(?)", (zname,)).fetchone()
        if dup_name:
            raise ValidationError(f"Zone name '{zname}' already exists.")
        conn.execute(
            "INSERT INTO zones (zone_id, zone_name, description, created_at) VALUES (?, ?, ?, ?)",
            (zid, zname, desc, _now_str()),
        )
    return zid


def get_zones_df(db_path: str = DB_PATH) -> pd.DataFrame:
    query = """
        SELECT
            z.zone_id,
            z.zone_name,
            z.description,
            COUNT(DISTINCT c.customer_id) AS customer_count,
            COUNT(DISTINCT o.order_id) AS order_count,
            z.created_at
        FROM zones z
        LEFT JOIN customers c ON c.zone_id = z.zone_id
        LEFT JOIN orders o ON o.zone_id = z.zone_id
        GROUP BY z.zone_id, z.zone_name, z.description, z.created_at
        ORDER BY z.zone_id ASC
    """
    with get_connection(db_path) as conn:
        return pd.read_sql_query(query, conn)


def assign_customer_to_zone(customer_id: str, zone_id: str, db_path: str = DB_PATH) -> None:
    cid = _validate_id(customer_id, "Customer ID")
    zid = _validate_id(zone_id, "Zone ID")
    with get_connection(db_path) as conn:
        if not conn.execute("SELECT 1 FROM customers WHERE customer_id = ?", (cid,)).fetchone():
            raise ValidationError(f"Customer '{cid}' not found.")
        if not conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone():
            raise ValidationError(f"Zone '{zid}' not found.")
        conn.execute("UPDATE customers SET zone_id = ? WHERE customer_id = ?", (zid, cid))


def assign_order_to_zone(order_id: str, zone_id: str, db_path: str = DB_PATH) -> None:
    oid = _validate_id(order_id, "Order ID")
    zid = _validate_id(zone_id, "Zone ID")
    with get_connection(db_path) as conn:
        if not conn.execute("SELECT 1 FROM orders WHERE order_id = ?", (oid,)).fetchone():
            raise ValidationError(f"Order '{oid}' not found.")
        if not conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone():
            raise ValidationError(f"Zone '{zid}' not found.")
        conn.execute(
            "UPDATE orders SET zone_id = ?, updated_at = ? WHERE order_id = ?",
            (zid, _now_str(), oid),
        )


# ---------------------------------------------------------------------------
# CUSTOMER OPERATIONS
# ---------------------------------------------------------------------------

def add_customer(
    customer_id: str,
    name: str,
    phone: str,
    address: str,
    zone_id: Optional[str] = None,
    db_path: str = DB_PATH,
) -> str:
    cid = _validate_id(customer_id, "Customer ID")
    cname = _clean_text(name, "Customer Name", required=True, max_len=120)
    cphone = _validate_phone(phone)
    caddr = _clean_text(address, "Customer Address", required=True, max_len=300)
    zid = _validate_id(zone_id, "Zone ID") if zone_id else None

    with get_connection(db_path) as conn:
        if conn.execute("SELECT 1 FROM customers WHERE customer_id = ?", (cid,)).fetchone():
            raise ValidationError(f"Customer ID '{cid}' already exists.")
        if conn.execute("SELECT 1 FROM customers WHERE phone = ?", (cphone,)).fetchone():
            raise ValidationError(f"Phone number '{cphone}' is already registered to another customer.")
        if zid and not conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone():
            raise ValidationError(f"Zone '{zid}' does not exist.")
        conn.execute(
            """
            INSERT INTO customers (customer_id, name, phone, address, zone_id, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (cid, cname, cphone, caddr, zid, _now_str()),
        )
    return cid


def update_customer(
    customer_id: str,
    name: str,
    phone: str,
    address: str,
    zone_id: Optional[str] = None,
    db_path: str = DB_PATH,
) -> None:
    cid = _validate_id(customer_id, "Customer ID")
    cname = _clean_text(name, "Customer Name", required=True, max_len=120)
    cphone = _validate_phone(phone)
    caddr = _clean_text(address, "Customer Address", required=True, max_len=300)
    zid = _validate_id(zone_id, "Zone ID") if zone_id else None

    with get_connection(db_path) as conn:
        if not conn.execute("SELECT 1 FROM customers WHERE customer_id = ?", (cid,)).fetchone():
            raise ValidationError(f"Customer '{cid}' not found.")
        if conn.execute(
            "SELECT 1 FROM customers WHERE phone = ? AND customer_id != ?",
            (cphone, cid),
        ).fetchone():
            raise ValidationError(f"Phone number '{cphone}' belongs to another customer.")
        if zid and not conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone():
            raise ValidationError(f"Zone '{zid}' does not exist.")
        conn.execute(
            """
            UPDATE customers
            SET name = ?, phone = ?, address = ?, zone_id = ?
            WHERE customer_id = ?
            """,
            (cname, cphone, caddr, zid, cid),
        )


def delete_customer(customer_id: str, db_path: str = DB_PATH) -> None:
    cid = _validate_id(customer_id, "Customer ID")
    with get_connection(db_path) as conn:
        if not conn.execute("SELECT 1 FROM customers WHERE customer_id = ?", (cid,)).fetchone():
            raise ValidationError(f"Customer '{cid}' not found.")
        order_count = conn.execute("SELECT COUNT(*) FROM orders WHERE customer_id = ?", (cid,)).fetchone()[0]
        if order_count > 0:
            raise ValidationError(
                f"Cannot delete customer '{cid}' because they have {order_count} existing order(s)."
            )
        conn.execute("DELETE FROM customers WHERE customer_id = ?", (cid,))


def get_customers_df(db_path: str = DB_PATH) -> pd.DataFrame:
    query = """
        SELECT
            c.customer_id,
            c.name,
            c.phone,
            c.address,
            COALESCE(c.zone_id, '') AS zone_id,
            COALESCE(z.zone_name, 'Unassigned') AS zone_name,
            COUNT(o.order_id) AS total_orders,
            c.created_at
        FROM customers c
        LEFT JOIN zones z ON z.zone_id = c.zone_id
        LEFT JOIN orders o ON o.customer_id = c.customer_id
        GROUP BY c.customer_id, c.name, c.phone, c.address, c.zone_id, z.zone_name, c.created_at
        ORDER BY c.customer_id ASC
    """
    with get_connection(db_path) as conn:
        return pd.read_sql_query(query, conn)


def import_customers_from_df(df: pd.DataFrame, db_path: str = DB_PATH) -> Tuple[int, List[str]]:
    """Import customers from an Excel DataFrame. Returns (inserted_count, error_messages)."""
    if df is None or df.empty:
        raise ValidationError("The uploaded Excel file contains no rows.")

    normalized = {str(col).strip().lower().replace(" ", "_"): col for col in df.columns}
    required_cols = {"name", "phone", "address"}
    missing = [c for c in required_cols if c not in normalized]
    if missing:
        raise ValidationError(f"Missing required column(s) in Excel: {', '.join(missing)}")

    inserted = 0
    errors: List[str] = []

    for idx, row in df.iterrows():
        row_num = idx + 2
        try:
            raw_id = row[normalized["customer_id"]] if "customer_id" in normalized else None
            cid = (
                str(raw_id).strip().upper()
                if raw_id is not None and pd.notna(raw_id) and str(raw_id).strip()
                else generate_customer_id(db_path)
            )
            name = row[normalized["name"]]
            raw_phone = row[normalized["phone"]]
            if isinstance(raw_phone, float) and raw_phone.is_integer():
                phone = str(int(raw_phone))
            else:
                phone = raw_phone
            address = row[normalized["address"]]
            zone_val = row[normalized["zone_id"]] if "zone_id" in normalized else None
            zid = str(zone_val).strip().upper() if zone_val is not None and pd.notna(zone_val) and str(zone_val).strip() else None

            add_customer(cid, name, phone, address, zid, db_path=db_path)
            inserted += 1
        except Exception as exc:
            errors.append(f"Row {row_num}: {exc}")

    return inserted, errors


# ---------------------------------------------------------------------------
# RIDER OPERATIONS
# ---------------------------------------------------------------------------

def add_rider(
    rider_id: str,
    name: str,
    phone: str,
    availability: str = "Available",
    db_path: str = DB_PATH,
) -> str:
    rid = _validate_id(rider_id, "Rider ID")
    rname = _clean_text(name, "Rider Name", required=True, max_len=120)
    rphone = _validate_phone(phone)
    if availability not in RIDER_AVAILABILITIES:
        raise ValidationError(f"Availability must be one of {RIDER_AVAILABILITIES}.")

    with get_connection(db_path) as conn:
        if conn.execute("SELECT 1 FROM riders WHERE rider_id = ?", (rid,)).fetchone():
            raise ValidationError(f"Rider ID '{rid}' already exists.")
        if conn.execute("SELECT 1 FROM riders WHERE phone = ?", (rphone,)).fetchone():
            raise ValidationError(f"Phone number '{rphone}' is already registered to another rider.")
        conn.execute(
            "INSERT INTO riders (rider_id, name, phone, availability, created_at) VALUES (?, ?, ?, ?, ?)",
            (rid, rname, rphone, availability, _now_str()),
        )
    return rid


def update_rider(
    rider_id: str,
    name: str,
    phone: str,
    availability: str,
    db_path: str = DB_PATH,
) -> None:
    rid = _validate_id(rider_id, "Rider ID")
    rname = _clean_text(name, "Rider Name", required=True, max_len=120)
    rphone = _validate_phone(phone)
    if availability not in RIDER_AVAILABILITIES:
        raise ValidationError(f"Availability must be one of {RIDER_AVAILABILITIES}.")

    with get_connection(db_path) as conn:
        if not conn.execute("SELECT 1 FROM riders WHERE rider_id = ?", (rid,)).fetchone():
            raise ValidationError(f"Rider '{rid}' not found.")
        if conn.execute(
            "SELECT 1 FROM riders WHERE phone = ? AND rider_id != ?",
            (rphone, rid),
        ).fetchone():
            raise ValidationError(f"Phone number '{rphone}' belongs to another rider.")
        conn.execute(
            "UPDATE riders SET name = ?, phone = ?, availability = ? WHERE rider_id = ?",
            (rname, rphone, availability, rid),
        )


def get_riders_df(db_path: str = DB_PATH) -> pd.DataFrame:
    query = """
        SELECT
            r.rider_id,
            r.name,
            r.phone,
            r.availability,
            COALESCE(SUM(CASE WHEN da.delivery_status IN ('Assigned', 'Pickup', 'In Transit') THEN 1 ELSE 0 END), 0) AS active_workload,
            COALESCE(SUM(CASE WHEN da.delivery_status = 'Delivered' THEN 1 ELSE 0 END), 0) AS delivered_count,
            COALESCE(SUM(CASE WHEN da.delivery_status = 'Failed' THEN 1 ELSE 0 END), 0) AS failed_count,
            COUNT(da.assignment_id) AS total_assigned,
            COALESCE(MAX(da.assigned_at), '') AS last_assigned_at,
            r.created_at
        FROM riders r
        LEFT JOIN delivery_assignments da ON da.rider_id = r.rider_id
        GROUP BY r.rider_id, r.name, r.phone, r.availability, r.created_at
        ORDER BY r.rider_id ASC
    """
    with get_connection(db_path) as conn:
        return pd.read_sql_query(query, conn)


# ---------------------------------------------------------------------------
# ORDER OPERATIONS
# ---------------------------------------------------------------------------

def create_order(
    customer_id: str,
    zone_id: str,
    delivery_address: str,
    order_date: str,
    expected_delivery_time: str,
    order_id: Optional[str] = None,
    db_path: str = DB_PATH,
) -> str:
    oid = _validate_id(order_id, "Order ID") if order_id else generate_order_id(db_path)
    cid = _validate_id(customer_id, "Customer ID")
    zid = _validate_id(zone_id, "Zone ID")
    addr = _clean_text(delivery_address, "Delivery Address", required=True, max_len=300)
    odate = _clean_text(order_date, "Order Date", required=True, max_len=20)
    try:
        datetime.strptime(odate[:10], "%Y-%m-%d")
        odate = odate[:10]
    except ValueError:
        raise ValidationError("Order Date must be in YYYY-MM-DD format.")
    exp_dt = _validate_datetime_str(expected_delivery_time, "Expected Delivery Time")

    now = _now_str()
    with get_connection(db_path) as conn:
        if conn.execute("SELECT 1 FROM orders WHERE order_id = ?", (oid,)).fetchone():
            raise ValidationError(f"Order ID '{oid}' already exists.")
        if not conn.execute("SELECT 1 FROM customers WHERE customer_id = ?", (cid,)).fetchone():
            raise ValidationError(f"Customer '{cid}' does not exist.")
        if not conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone():
            raise ValidationError(f"Zone '{zid}' does not exist.")
        conn.execute(
            """
            INSERT INTO orders (
                order_id, customer_id, zone_id, delivery_address,
                order_date, expected_delivery_time, status, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, 'Pending', ?, ?)
            """,
            (oid, cid, zid, addr, odate, exp_dt, now, now),
        )
    return oid


def update_order(
    order_id: str,
    zone_id: str,
    delivery_address: str,
    expected_delivery_time: str,
    customer_id: Optional[str] = None,
    order_date: Optional[str] = None,
    db_path: str = DB_PATH,
) -> None:
    oid = _validate_id(order_id, "Order ID")
    zid = _validate_id(zone_id, "Zone ID")
    addr = _clean_text(delivery_address, "Delivery Address", required=True, max_len=300)
    exp_dt = _validate_datetime_str(expected_delivery_time, "Expected Delivery Time")

    with get_connection(db_path) as conn:
        row = conn.execute(
            "SELECT customer_id, order_date, status FROM orders WHERE order_id = ?",
            (oid,),
        ).fetchone()
        if not row:
            raise ValidationError(f"Order '{oid}' not found.")
        if not conn.execute("SELECT 1 FROM zones WHERE zone_id = ?", (zid,)).fetchone():
            raise ValidationError(f"Zone '{zid}' does not exist.")

        new_cid = _validate_id(customer_id, "Customer ID") if customer_id else row["customer_id"]
        if not conn.execute("SELECT 1 FROM customers WHERE customer_id = ?", (new_cid,)).fetchone():
            raise ValidationError(f"Customer '{new_cid}' does not exist.")

        new_odate = row["order_date"]
        if order_date is not None:
            odate_clean = _clean_text(order_date, "Order Date", required=True, max_len=20)
            try:
                datetime.strptime(odate_clean[:10], "%Y-%m-%d")
                new_odate = odate_clean[:10]
            except ValueError:
                raise ValidationError("Order Date must be in YYYY-MM-DD format.")

        conn.execute(
            """
            UPDATE orders
            SET customer_id = ?, zone_id = ?, delivery_address = ?,
                order_date = ?, expected_delivery_time = ?, updated_at = ?
            WHERE order_id = ?
            """,
            (new_cid, zid, addr, new_odate, exp_dt, _now_str(), oid),
        )


def delete_order(order_id: str, db_path: str = DB_PATH) -> None:
    oid = _validate_id(order_id, "Order ID")
    with get_connection(db_path) as conn:
        row = conn.execute("SELECT status FROM orders WHERE order_id = ?", (oid,)).fetchone()
        if not row:
            raise ValidationError(f"Order '{oid}' not found.")
        if row["status"] != "Pending":
            raise ValidationError("Only 'Pending' (unassigned) orders can be deleted.")
        conn.execute("DELETE FROM orders WHERE order_id = ?", (oid,))


def get_orders_df(db_path: str = DB_PATH) -> pd.DataFrame:
    query = """
        SELECT
            o.order_id,
            o.customer_id,
            c.name AS customer_name,
            c.phone AS customer_phone,
            o.zone_id,
            z.zone_name,
            o.delivery_address,
            o.order_date,
            o.expected_delivery_time,
            o.status,
            COALESCE(da.rider_id, '') AS rider_id,
            COALESCE(r.name, 'Unassigned') AS rider_name,
            COALESCE(da.assigned_at, '') AS assigned_at,
            COALESCE(da.pickup_time, '') AS pickup_time,
            COALESCE(da.in_transit_time, '') AS in_transit_time,
            COALESCE(da.delivered_at, '') AS delivered_at,
            COALESCE(da.pod_reference, '') AS pod_reference,
            COALESCE(da.attempt_notes, '') AS attempt_notes,
            o.created_at,
            o.updated_at
        FROM orders o
        JOIN customers c ON c.customer_id = o.customer_id
        JOIN zones z ON z.zone_id = o.zone_id
        LEFT JOIN delivery_assignments da ON da.order_id = o.order_id
        LEFT JOIN riders r ON r.rider_id = da.rider_id
        ORDER BY o.created_at DESC, o.order_id DESC
    """
    with get_connection(db_path) as conn:
        return pd.read_sql_query(query, conn)


def import_orders_from_df(df: pd.DataFrame, db_path: str = DB_PATH) -> Tuple[int, List[str]]:
    """Import orders from an Excel DataFrame. Returns (inserted_count, error_messages)."""
    if df is None or df.empty:
        raise ValidationError("The uploaded Excel file contains no rows.")

    normalized = {str(col).strip().lower().replace(" ", "_"): col for col in df.columns}
    required_cols = {"customer_id", "zone_id", "delivery_address", "order_date", "expected_delivery_time"}
    missing = [c for c in required_cols if c not in normalized]
    if missing:
        raise ValidationError(f"Missing required column(s) in Excel: {', '.join(missing)}")

    inserted = 0
    errors: List[str] = []
    for idx, row in df.iterrows():
        row_num = idx + 2
        try:
            raw_oid = row[normalized["order_id"]] if "order_id" in normalized else None
            oid = (
                str(raw_oid).strip().upper()
                if raw_oid is not None and pd.notna(raw_oid) and str(raw_oid).strip()
                else None
            )
            cid = str(row[normalized["customer_id"]]).strip()
            zid = str(row[normalized["zone_id"]]).strip()
            addr = str(row[normalized["delivery_address"]]).strip()
            odate = str(row[normalized["order_date"]]).strip()
            exp_dt = str(row[normalized["expected_delivery_time"]]).strip()
            create_order(cid, zid, addr, odate, exp_dt, order_id=oid, db_path=db_path)
            inserted += 1
        except Exception as exc:
            errors.append(f"Row {row_num}: {exc}")

    return inserted, errors


# ---------------------------------------------------------------------------
# FAIR WORKLOAD RIDER ASSIGNMENT
# ---------------------------------------------------------------------------

def get_available_riders_ranked(db_path: str = DB_PATH) -> pd.DataFrame:
    """
    Return all Available riders sorted fairly by:
      1. Lowest active_workload (Assigned / Pickup / In Transit)
      2. Lowest total_assigned (lifetime tie-breaker)
      3. Oldest last_assigned_at (round-robin fairness)
      4. rider_id ASC
    """
    riders_df = get_riders_df(db_path)
    available = riders_df[riders_df["availability"] == "Available"].copy()
    if available.empty:
        return available
    available = available.sort_values(
        by=["active_workload", "total_assigned", "last_assigned_at", "rider_id"],
        ascending=[True, True, True, True],
    ).reset_index(drop=True)
    return available


def select_fair_rider(db_path: str = DB_PATH) -> str:
    """Choose the best available rider based on lowest active & total workload."""
    ranked = get_available_riders_ranked(db_path)
    if ranked.empty:
        raise ValidationError("No available riders are currently free for assignment.")
    return str(ranked.iloc[0]["rider_id"])


def assign_order_to_rider(
    order_id: str,
    rider_id: Optional[str] = None,
    notes: str = "",
    db_path: str = DB_PATH,
) -> str:
    """
    Assign a Pending order to a rider (or auto-select via fair workload if rider_id is None).
    Strictly blocks assigning to Unavailable riders or already delivered/failed orders.
    """
    oid = _validate_id(order_id, "Order ID")
    chosen_rider = _validate_id(rider_id, "Rider ID") if rider_id else select_fair_rider(db_path)
    clean_notes = _clean_text(notes, "Assignment Notes", required=False, max_len=300)
    if not clean_notes:
        clean_notes = "Assigned via fair workload dispatcher." if rider_id is None else "Manually assigned to available rider."

    now = _now_str()
    with get_connection(db_path) as conn:
        order_row = conn.execute("SELECT status FROM orders WHERE order_id = ?", (oid,)).fetchone()
        if not order_row:
            raise ValidationError(f"Order '{oid}' not found.")
        if order_row["status"] in ("Delivered", "Failed"):
            raise ValidationError(f"Cannot assign order '{oid}' because its status is '{order_row['status']}'.")
        if order_row["status"] in ("Pickup", "In Transit"):
            raise ValidationError(f"Order '{oid}' is already '{order_row['status']}' and cannot be reassigned.")

        rider_row = conn.execute(
            "SELECT rider_id, name, availability FROM riders WHERE rider_id = ?",
            (chosen_rider,),
        ).fetchone()
        if not rider_row:
            raise ValidationError(f"Rider '{chosen_rider}' not found.")
        if rider_row["availability"] != "Available":
            raise ValidationError(
                f"Cannot assign order '{oid}' to rider '{rider_row['name']}' ({chosen_rider}) because they are Unavailable."
            )

        existing_assignment = conn.execute(
            "SELECT assignment_id FROM delivery_assignments WHERE order_id = ?",
            (oid,),
        ).fetchone()

        if existing_assignment:
            conn.execute(
                """
                UPDATE delivery_assignments
                SET rider_id = ?, assigned_at = ?, delivery_status = 'Assigned',
                    attempt_notes = ?, updated_at = ?
                WHERE order_id = ?
                """,
                (chosen_rider, now, clean_notes, now, oid),
            )
        else:
            conn.execute(
                """
                INSERT INTO delivery_assignments (
                    order_id, rider_id, assigned_at, delivery_status, attempt_notes, updated_at
                ) VALUES (?, ?, ?, 'Assigned', ?, ?)
                """,
                (oid, chosen_rider, now, clean_notes, now),
            )

        conn.execute(
            "UPDATE orders SET status = 'Assigned', updated_at = ? WHERE order_id = ?",
            (now, oid),
        )
        conn.execute(
            """
            INSERT INTO delivery_tracking_history (
                order_id, rider_id, status, notes, pod_reference, event_time
            ) VALUES (?, ?, 'Assigned', ?, '', ?)
            """,
            (oid, chosen_rider, clean_notes, now),
        )

    return chosen_rider


def auto_assign_all_pending(db_path: str = DB_PATH) -> List[Tuple[str, str]]:
    """Fairly assign all Pending orders one by one. Returns list of (order_id, rider_id)."""
    orders_df = get_orders_df(db_path)
    pending_ids = orders_df[orders_df["status"] == "Pending"]["order_id"].tolist()
    if not pending_ids:
        raise ValidationError("There are no Pending orders to assign.")

    assigned_pairs: List[Tuple[str, str]] = []
    for oid in pending_ids:
        rid = assign_order_to_rider(oid, rider_id=None, db_path=db_path)
        assigned_pairs.append((oid, rid))
    return assigned_pairs


def get_assignments_df(db_path: str = DB_PATH) -> pd.DataFrame:
    query = """
        SELECT
            da.assignment_id,
            da.order_id,
            o.customer_id,
            c.name AS customer_name,
            z.zone_id,
            z.zone_name,
            o.delivery_address,
            o.expected_delivery_time,
            da.rider_id,
            r.name AS rider_name,
            r.availability AS rider_availability,
            da.delivery_status,
            da.assigned_at,
            da.pickup_time,
            da.in_transit_time,
            da.delivered_at,
            da.pod_reference,
            da.attempt_notes,
            da.updated_at
        FROM delivery_assignments da
        JOIN orders o ON o.order_id = da.order_id
        JOIN customers c ON c.customer_id = o.customer_id
        JOIN zones z ON z.zone_id = o.zone_id
        JOIN riders r ON r.rider_id = da.rider_id
        ORDER BY da.assigned_at DESC, da.assignment_id DESC
    """
    with get_connection(db_path) as conn:
        return pd.read_sql_query(query, conn)


# ---------------------------------------------------------------------------
# DELIVERY TRACKING & PROOF-OF-DELIVERY
# ---------------------------------------------------------------------------

def update_delivery_tracking(
    order_id: str,
    new_status: str,
    attempt_notes: str = "",
    pod_reference: str = "",
    event_datetime: Optional[str] = None,
    db_path: str = DB_PATH,
) -> None:
    """
    Update delivery tracking status (Pickup, In Transit, Delivered, Failed),
    save attempt notes, proof-of-delivery reference, and date/time.
    """
    oid = _validate_id(order_id, "Order ID")
    if new_status not in TRACKING_STATUSES:
        raise ValidationError(f"Delivery status must be one of {TRACKING_STATUSES}.")

    notes = _clean_text(attempt_notes, "Delivery Attempt Notes", required=False, max_len=500)
    pod = _clean_text(pod_reference, "Proof-of-Delivery Reference", required=False, max_len=150)
    event_ts = _validate_datetime_str(event_datetime, "Delivery Date & Time") if event_datetime else _now_str()

    if new_status == "Delivered" and not pod:
        raise ValidationError("Proof-of-Delivery (POD) reference is required when marking an order as Delivered.")
    if new_status == "Failed" and not notes:
        raise ValidationError("Delivery attempt notes are required when marking an order as Failed.")

    with get_connection(db_path) as conn:
        assignment = conn.execute(
            "SELECT * FROM delivery_assignments WHERE order_id = ?",
            (oid,),
        ).fetchone()
        if not assignment:
            raise ValidationError(
                f"Order '{oid}' has not been assigned to a rider yet. Assign a rider before updating tracking."
            )

        pickup_time = assignment["pickup_time"]
        in_transit_time = assignment["in_transit_time"]
        delivered_at = assignment["delivered_at"]

        if new_status == "Pickup":
            pickup_time = event_ts
        elif new_status == "In Transit":
            if not pickup_time:
                pickup_time = event_ts
            in_transit_time = event_ts
        elif new_status in ("Delivered", "Failed"):
            if not pickup_time:
                pickup_time = event_ts
            if not in_transit_time:
                in_transit_time = event_ts
            delivered_at = event_ts

        conn.execute(
            """
            UPDATE delivery_assignments
            SET delivery_status = ?,
                pickup_time = ?,
                in_transit_time = ?,
                delivered_at = ?,
                attempt_notes = ?,
                pod_reference = ?,
                updated_at = ?
            WHERE order_id = ?
            """,
            (
                new_status,
                pickup_time,
                in_transit_time,
                delivered_at,
                notes if notes else assignment["attempt_notes"],
                pod if pod else assignment["pod_reference"],
                _now_str(),
                oid,
            ),
        )
        conn.execute(
            "UPDATE orders SET status = ?, updated_at = ? WHERE order_id = ?",
            (new_status, _now_str(), oid),
        )
        conn.execute(
            """
            INSERT INTO delivery_tracking_history (
                order_id, rider_id, status, notes, pod_reference, event_time
            ) VALUES (?, ?, ?, ?, ?, ?)
            """,
            (oid, assignment["rider_id"], new_status, notes, pod, event_ts),
        )


def get_tracking_history_df(order_id: Optional[str] = None, db_path: str = DB_PATH) -> pd.DataFrame:
    base_query = """
        SELECT
            h.history_id,
            h.order_id,
            COALESCE(h.rider_id, '') AS rider_id,
            COALESCE(r.name, 'Unassigned') AS rider_name,
            h.status,
            h.notes,
            h.pod_reference,
            h.event_time
        FROM delivery_tracking_history h
        LEFT JOIN riders r ON r.rider_id = h.rider_id
    """
    with get_connection(db_path) as conn:
        if order_id:
            return pd.read_sql_query(
                base_query + " WHERE h.order_id = ? ORDER BY h.event_time DESC, h.history_id DESC",
                conn,
                params=(order_id,),
            )
        return pd.read_sql_query(
            base_query + " ORDER BY h.event_time DESC, h.history_id DESC",
            conn,
        )


# ---------------------------------------------------------------------------
# DASHBOARD METRICS & REPORTS (PANDAS + NUMPY)
# ---------------------------------------------------------------------------

def get_dashboard_metrics(db_path: str = DB_PATH) -> Dict[str, Any]:
    orders_df = get_orders_df(db_path)
    riders_df = get_riders_df(db_path)

    total_orders = int(len(orders_df))
    delivered_orders = int((orders_df["status"] == "Delivered").sum()) if total_orders else 0
    pending_orders = int((orders_df["status"] == "Pending").sum()) if total_orders else 0
    active_orders = int(orders_df["status"].isin(["Assigned", "Pickup", "In Transit"]).sum()) if total_orders else 0
    failed_orders = int((orders_df["status"] == "Failed").sum()) if total_orders else 0

    total_riders = int(len(riders_df))
    available_riders = int((riders_df["availability"] == "Available").sum()) if total_riders else 0

    completed = delivered_orders + failed_orders
    success_rate = float(np.round((delivered_orders / completed) * 100, 1)) if completed > 0 else 0.0

    delayed_df = get_delayed_orders_df(db_path)
    delayed_count = int(len(delayed_df))

    avail_workloads = riders_df.loc[riders_df["availability"] == "Available", "active_workload"].to_numpy()
    avg_workload = float(np.round(np.mean(avail_workloads), 2)) if avail_workloads.size > 0 else 0.0

    return {
        "total_orders": total_orders,
        "delivered_orders": delivered_orders,
        "pending_orders": pending_orders,
        "active_orders": active_orders,
        "failed_orders": failed_orders,
        "total_riders": total_riders,
        "available_riders": available_riders,
        "success_rate": success_rate,
        "delayed_orders": delayed_count,
        "avg_available_workload": avg_workload,
    }


def get_delayed_orders_df(db_path: str = DB_PATH) -> pd.DataFrame:
    """
    Identify delayed orders using Pandas & NumPy:
      - Delivered orders where delivered_at > expected_delivery_time
      - Undelivered (non-Delivered, non-Failed) orders where current time > expected_delivery_time
    """
    orders_df = get_orders_df(db_path)
    if orders_df.empty:
        return pd.DataFrame(
            columns=[
                "order_id",
                "customer_name",
                "zone_name",
                "rider_name",
                "status",
                "expected_delivery_time",
                "actual_or_check_time",
                "delay_minutes",
                "delay_type",
            ]
        )

    df = orders_df.copy()
    df["expected_dt"] = pd.to_datetime(df["expected_delivery_time"], errors="coerce")
    df["delivered_dt"] = pd.to_datetime(df["delivered_at"], errors="coerce")
    now_dt = pd.Timestamp.now()

    is_delivered = df["status"] == "Delivered"
    is_open = ~df["status"].isin(["Delivered", "Failed"])

    delivered_late = is_delivered & df["delivered_dt"].notna() & (df["delivered_dt"] > df["expected_dt"])
    open_overdue = is_open & (now_dt > df["expected_dt"])

    delayed = df[delivered_late | open_overdue].copy()
    if delayed.empty:
        return pd.DataFrame(
            columns=[
                "order_id",
                "customer_name",
                "zone_name",
                "rider_name",
                "status",
                "expected_delivery_time",
                "actual_or_check_time",
                "delay_minutes",
                "delay_type",
            ]
        )

    actual_times = np.where(
        delayed["status"] == "Delivered",
        delayed["delivered_dt"],
        now_dt,
    )
    delayed["actual_dt"] = pd.to_datetime(actual_times)
    delayed["delay_minutes"] = np.round(
        (delayed["actual_dt"] - delayed["expected_dt"]).dt.total_seconds() / 60.0, 1
    )
    delayed["delay_type"] = np.where(
        delayed["status"] == "Delivered",
        "Delivered Late",
        "Overdue (In Progress / Pending)",
    )
    delayed["actual_or_check_time"] = delayed["actual_dt"].dt.strftime("%Y-%m-%d %H:%M:%S")

    cols = [
        "order_id",
        "customer_name",
        "zone_name",
        "rider_name",
        "status",
        "expected_delivery_time",
        "actual_or_check_time",
        "delay_minutes",
        "delay_type",
    ]
    return delayed[cols].sort_values(by="delay_minutes", ascending=False).reset_index(drop=True)


def get_daily_summary_df(db_path: str = DB_PATH) -> pd.DataFrame:
    orders_df = get_orders_df(db_path)
    if orders_df.empty:
        return pd.DataFrame(
            columns=["order_date", "total_orders", "delivered", "failed", "in_progress", "pending", "success_rate_pct"]
        )

    grouped = (
        orders_df.groupby("order_date", as_index=False)
        .agg(
            total_orders=("order_id", "count"),
            delivered=("status", lambda s: int((s == "Delivered").sum())),
            failed=("status", lambda s: int((s == "Failed").sum())),
            in_progress=("status", lambda s: int(s.isin(["Assigned", "Pickup", "In Transit"]).sum())),
            pending=("status", lambda s: int((s == "Pending").sum())),
        )
        .sort_values("order_date", ascending=True)
        .reset_index(drop=True)
    )
    completed = grouped["delivered"] + grouped["failed"]
    grouped["success_rate_pct"] = np.where(
        completed > 0,
        np.round((grouped["delivered"] / completed) * 100.0, 1),
        0.0,
    )
    return grouped


def get_rider_workload_report_df(db_path: str = DB_PATH) -> pd.DataFrame:
    riders_df = get_riders_df(db_path)
    if riders_df.empty:
        return riders_df
    df = riders_df.copy()
    completed = df["delivered_count"] + df["failed_count"]
    df["success_rate_pct"] = np.where(
        completed > 0,
        np.round((df["delivered_count"] / completed) * 100.0, 1),
        0.0,
    )
    return df[
        [
            "rider_id",
            "name",
            "phone",
            "availability",
            "active_workload",
            "delivered_count",
            "failed_count",
            "total_assigned",
            "success_rate_pct",
            "last_assigned_at",
        ]
    ].sort_values(by=["total_assigned", "active_workload"], ascending=[False, False]).reset_index(drop=True)


def get_outcome_summary_by_zone_df(db_path: str = DB_PATH) -> pd.DataFrame:
    orders_df = get_orders_df(db_path)
    if orders_df.empty:
        return pd.DataFrame(columns=["zone_name", "delivered", "failed", "in_progress", "pending", "total_orders"])

    return (
        orders_df.groupby("zone_name", as_index=False)
        .agg(
            total_orders=("order_id", "count"),
            delivered=("status", lambda s: int((s == "Delivered").sum())),
            failed=("status", lambda s: int((s == "Failed").sum())),
            in_progress=("status", lambda s: int(s.isin(["Assigned", "Pickup", "In Transit"]).sum())),
            pending=("status", lambda s: int((s == "Pending").sum())),
        )
        .sort_values("total_orders", ascending=False)
        .reset_index(drop=True)
    )


def export_dataframes_to_excel(sheets: Dict[str, pd.DataFrame]) -> bytes:
    """Export one or more DataFrames into a styled blue-and-white Excel workbook."""
    output = BytesIO()
    header_fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    header_alignment = Alignment(horizontal="left", vertical="center")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for raw_name, df in sheets.items():
            sheet_name = re.sub(r"[\\/*?:\[\]]", "_", str(raw_name))[:31] or "Sheet1"
            safe_df = df.copy() if df is not None else pd.DataFrame()
            safe_df.to_excel(writer, sheet_name=sheet_name, index=False)

            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            for col_idx, col_name in enumerate(safe_df.columns, start=1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_alignment

                series_vals = safe_df[col_name].astype(str).tolist() if not safe_df.empty else []
                max_len = max([len(str(col_name))] + [len(v) for v in series_vals] + [10])
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 48)

    output.seek(0)
    return output.getvalue()

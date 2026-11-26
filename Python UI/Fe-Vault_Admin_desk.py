#!/usr/bin/env python3
"""
Fe-Vault Admin Desktop Application
Offline Locker Monitoring, Log Inspection, & Report Generation System

Note: Locker statuses (Available / Occupied / Maintenance) are set on the
locker touchscreen panel itself and synced via SD card (.csv).
The desktop application displays locker statuses in read-only mode while
accurately tracking maintenance mode transitions (MAINT_ON / MAINT_OFF /
Maintenance status) independently from occupancy status.

Implements the Ferrum Vault (Fe-Vault) ERD schema:
  - Admin(admin_id, username, password_hash, security_pin, role)
  - Lockers(locker_id, locker_number, status, maintenance_mode, door_state, updated_at)
  - QR_Codes(qr_id, locker_id, token_hash, pin_hash, is_active, created_at)
  - Locker_Activities(activity_id, locker_id, qr_id, admin_id, report_log_id, event, timestamp)
  - Report_Logs(report_log_id, admin_id, scope, data_source, generated_at)
  - Logs(log_id, admin_id, action, details, timestamp)
"""

import csv
import hashlib
import os
import re
import secrets
import sqlite3
import sys
import time
from datetime import datetime, timezone, timedelta
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


def resource_path(filename: str) -> str:
    """Resolve bundled resource paths for both script execution and PyInstaller builds."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, filename)


def _find_logo_path(filename: str = "Fe-Vault.png") -> str | None:
    """Locate the emblem image file across bundled, script, and working directories."""
    candidates = [
        resource_path(filename),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), filename),
        os.path.join(os.getcwd(), filename),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def _set_windows_app_id(app_id: str = "FeVault.Admin.Desktop"):
    """Separate Python from generic python.exe taskbar grouping on Windows."""
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(app_id)
        except Exception:
            pass


def apply_window_logo(window: tk.Misc, filename: str = "Fe-Vault.png") -> list[tk.PhotoImage] | None:
    """Apply the Fe-Vault emblem as the window title-bar and taskbar icon."""
    logo_path = _find_logo_path(filename)
    if not logo_path:
        return None
    try:
        try:
            from PIL import Image, ImageTk  # type: ignore
            img = Image.open(logo_path).convert("RGBA")
            w, h = img.size
            side = min(w, h)
            left = (w - side) // 2
            top = (h - side) // 2
            square_img = img.crop((left, top, left + side, top + side))

            photos = [
                ImageTk.PhotoImage(square_img.resize((sz, sz), Image.Resampling.LANCZOS))
                for sz in (64, 48, 32, 16)
            ]
            window.iconphoto(True, *photos)
            return photos
        except Exception:
            photo = tk.PhotoImage(file=logo_path)
            window.iconphoto(True, photo)
            return [photo]
    except Exception:
        return None


# ==============================================================================
# CONFIGURATION & CONSTANTS
# ==============================================================================
APP_TITLE = "Fe-Vault — Admin Desktop Application"
MIN_DEFAULT_LOCKERS = 6
LOCKER_NUM_RE = re.compile(r"(\d+)")
MANILA_TZ = timezone(timedelta(hours=8))

# Superuser Security PIN required to authorize creating or removing an 'admin' account
SUPERUSER_SECURITY_PIN = os.getenv("FE_VAULT_SUPERUSER_PIN", "739482")

BG_DARK = "#0D1526"
BG_SIDEBAR = "#121E36"
BG_CARD = "#161B22"
BG_PANEL_GRAY = "#5A6572"
BG_BTN = "#172A4D"
BG_BTN_ACTIVE = "#1E3A6E"
BORDER_CYAN = "#1D7096"
TEXT_WHITE = "#F7F9FC"
TEXT_MUTED = "#9AA5B4"
ACCENT_GREEN = "#2ECC40"
ACCENT_RED = "#FF1A1A"
ACCENT_YELLOW = "#FFCC00"
ACCENT_BLUE = "#26438E"
TABLE_HEADER_BG = "#FFFFFF"
TABLE_ROW_ALT1 = "#B8B8B8"
TABLE_ROW_ALT2 = "#9A9A9A"


def parse_locker_number(raw_val, default: int = 1) -> int:
    """Extract a positive integer locker number from values like '1', 'L-02', 'lkc_3', or 'Locker 4'."""
    if raw_val is None:
        return default
    if isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
        num = int(raw_val)
        return num if num > 0 else default
    text = str(raw_val).strip()
    if not text:
        return default
    match = LOCKER_NUM_RE.search(text)
    if not match:
        return default
    num = int(match.group(1))
    return num if num > 0 else default


def normalize_timestamp(raw_ts: str | None) -> str:
    """Normalize formatted datetime, Unix epoch seconds (PH +08:00), '0', or blank."""
    ts = (raw_ts or "").strip()
    if not ts or ts == "0" or ts.lower() == "null":
        return ""
    if ts.isdigit():
        dt_ph = datetime.fromtimestamp(int(ts), tz=timezone.utc).astimezone(MANILA_TZ)
        return dt_ph.strftime("%Y-%m-%d %H:%M:%S")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(ts, fmt).strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            continue
    return ts


def is_maintenance_event(event_name: str | None) -> str | None:
    """
    Return 'ON' if an event turns maintenance mode on, 'OFF' if it turns
    maintenance mode off, or None if it does not directly toggle maintenance mode.
    """
    ev = (event_name or "").strip().upper()
    if ev in ("MAINT_ON", "MAINTENANCE_ON", "ENTER_MAINTENANCE", "MAINT_START"):
        return "ON"
    if ev in ("MAINT_OFF", "MAINTENANCE_OFF", "EXIT_MAINTENANCE", "MAINT_END"):
        return "OFF"
    return None


def is_maintenance_active(status_val: str | None, maint_flag: str | None = None) -> bool:
    """Return True if either the maintenance flag or status indicates maintenance mode."""
    if (maint_flag or "").strip().upper() in ("ON", "1", "TRUE", "MAINTENANCE"):
        return True
    st = (status_val or "").strip().lower()
    return st in ("maintenance", "maint", "maint_on", "on (maintenance)")


def lock_treeview_columns(tree: ttk.Treeview):
    """Prevent manual column divider dragging while allowing full-width proportional layout."""
    def _block_resize(event):
        if tree.identify_region(event.x, event.y) == "separator":
            return "break"

    tree.bind("<Button-1>", _block_resize, add="+")
    tree.bind("<B1-Motion>", _block_resize, add="+")


def hash_secret(secret_value: str, salt: str | None = None) -> str:
    """Return a salted PBKDF2-SHA256 hash formatted as 'salt$digest'."""
    if salt is None:
        salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        secret_value.encode("utf-8"),
        salt.encode("utf-8"),
        200_000,
    ).hex()
    return f"{salt}${digest}"


def verify_secret(secret_value: str, stored_value: str) -> bool:
    """Verify a secret against a 'salt$digest' hash (or legacy plain PIN fallback)."""
    if not secret_value or not stored_value:
        return False
    if "$" not in stored_value:
        return secrets.compare_digest(secret_value, stored_value)
    try:
        salt, expected_digest = stored_value.split("$", 1)
    except ValueError:
        return False
    actual_digest = hashlib.pbkdf2_hmac(
        "sha256",
        secret_value.encode("utf-8"),
        salt.encode("utf-8"),
        200_000,
    ).hex()
    return secrets.compare_digest(actual_digest, expected_digest)


def verify_superuser_pin(entered_pin: str) -> bool:
    """Verify the Superuser Security PIN in constant time."""
    return secrets.compare_digest(
        (entered_pin or "").strip(),
        SUPERUSER_SECURITY_PIN.strip(),
    )


# ==============================================================================
# RELATIONAL DATABASE MANAGER (EXACT ERD SCHEMA + READ-ONLY SD DB/CSV)
# ==============================================================================
class FeVaultDatabase:
    """Manages the local SQLite database following the Fe-Vault ERD schema."""

    def __init__(self, db_path: str = "fevault_desktop.db"):
        self.db_path = db_path
        self.conn: sqlite3.Connection | None = None
        self.imported_csv_rows: list[dict] = []
        self.data_source_label: str = db_path
        self.init_db(db_path)

    def init_db(self, db_path: str):
        if self.conn:
            try:
                self.conn.close()
            except Exception:
                pass
        self.db_path = db_path
        self.data_source_label = os.path.basename(db_path)
        self.imported_csv_rows = []
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        cur = self.conn.cursor()
        cur.execute("PRAGMA foreign_keys = ON;")

        # 1. Admin table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS Admin (
                admin_id TEXT PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                security_pin TEXT,
                role TEXT NOT NULL DEFAULT 'admin' CHECK (role IN ('admin', 'superuser'))
            )
        """)

        cur.execute("PRAGMA table_info(Admin)")
        admin_info = cur.fetchall()
        admin_cols = {row[1] for row in admin_info}
        pin_notnull = any(row[1] == "security_pin" and row[3] == 1 for row in admin_info)
        if "role" not in admin_cols:
            cur.execute("ALTER TABLE Admin ADD COLUMN role TEXT NOT NULL DEFAULT 'admin'")

        if pin_notnull:
            cur.execute("PRAGMA foreign_keys = OFF;")
            cur.execute("""
                CREATE TABLE Admin_new (
                    admin_id TEXT PRIMARY KEY,
                    username TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    security_pin TEXT,
                    role TEXT NOT NULL DEFAULT 'admin' CHECK (role IN ('admin', 'superuser'))
                )
            """)
            cur.execute("""
                INSERT OR IGNORE INTO Admin_new (admin_id, username, password_hash, security_pin, role)
                SELECT
                    admin_id,
                    username,
                    password_hash,
                    security_pin,
                    COALESCE(role, 'admin')
                FROM Admin
            """)
            cur.execute("DROP TABLE Admin")
            cur.execute("ALTER TABLE Admin_new RENAME TO Admin")
            cur.execute("PRAGMA foreign_keys = ON;")

        # Ensure legacy 'admin 1' / 'admin1' account is removed
        cur.execute("""
            DELETE FROM Admin
            WHERE LOWER(REPLACE(username, ' ', '')) = 'admin1'
               OR LOWER(REPLACE(admin_id, ' ', '')) = 'admin1'
        """)

        # 2. Lockers table (with maintenance_mode column preserved/added cleanly)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS Lockers (
                locker_id INTEGER PRIMARY KEY,
                locker_number INTEGER NOT NULL,
                status TEXT NOT NULL DEFAULT 'Available',
                maintenance_mode TEXT NOT NULL DEFAULT 'OFF',
                door_state TEXT NOT NULL DEFAULT 'Closed',
                updated_at TEXT
            )
        """)

        cur.execute("PRAGMA table_info(Lockers)")
        locker_cols = {row[1] for row in cur.fetchall()}
        if "locker_number" not in locker_cols:
            cur.execute("ALTER TABLE Lockers ADD COLUMN locker_number INTEGER")
            cur.execute("UPDATE Lockers SET locker_number = locker_id WHERE locker_number IS NULL")
        if "maintenance_mode" not in locker_cols:
            cur.execute("ALTER TABLE Lockers ADD COLUMN maintenance_mode TEXT NOT NULL DEFAULT 'OFF'")
            cur.execute("""
                UPDATE Lockers
                SET maintenance_mode = CASE
                    WHEN LOWER(COALESCE(status, '')) = 'maintenance' THEN 'ON'
                    ELSE 'OFF'
                END
            """)
        if "door_state" not in locker_cols:
            cur.execute("ALTER TABLE Lockers ADD COLUMN door_state TEXT DEFAULT 'Closed'")
            cur.execute("UPDATE Lockers SET door_state = 'Closed' WHERE door_state IS NULL")
        if "updated_at" not in locker_cols:
            cur.execute("ALTER TABLE Lockers ADD COLUMN updated_at TEXT")

        # 3. QR_Codes table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS QR_Codes (
                qr_id TEXT PRIMARY KEY,
                locker_id INTEGER NOT NULL,
                token_hash TEXT NOT NULL,
                pin_hash TEXT NOT NULL,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT,
                FOREIGN KEY (locker_id) REFERENCES Lockers(locker_id)
            )
        """)

        # 4. Report_Logs table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS Report_Logs (
                report_log_id TEXT PRIMARY KEY,
                admin_id TEXT NOT NULL,
                scope TEXT NOT NULL,
                data_source TEXT NOT NULL,
                generated_at TEXT NOT NULL,
                FOREIGN KEY (admin_id) REFERENCES Admin(admin_id)
            )
        """)

        # 5. Locker_Activities table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS Locker_Activities (
                activity_id TEXT PRIMARY KEY,
                locker_id INTEGER NOT NULL,
                qr_id TEXT,
                admin_id TEXT,
                report_log_id TEXT,
                event TEXT NOT NULL,
                timestamp TEXT,
                FOREIGN KEY (locker_id) REFERENCES Lockers(locker_id),
                FOREIGN KEY (qr_id) REFERENCES QR_Codes(qr_id),
                FOREIGN KEY (admin_id) REFERENCES Admin(admin_id),
                FOREIGN KEY (report_log_id) REFERENCES Report_Logs(report_log_id)
            )
        """)

        # 6. Logs table (admin audit logs)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS Logs (
                log_id INTEGER PRIMARY KEY AUTOINCREMENT,
                admin_id TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT,
                timestamp TEXT NOT NULL,
                FOREIGN KEY (admin_id) REFERENCES Admin(admin_id)
            )
        """)

        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        for i in range(1, MIN_DEFAULT_LOCKERS + 1):
            self._ensure_locker_exists(cur, i, status="Available", ts=now_str)

        self.conn.commit()

    def reset_session_state(self):
        """Resets locker statuses and clears imported SD card data on startup/exit."""
        self.imported_csv_rows = []
        if self.conn:
            try:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                cur = self.conn.cursor()
                cur.execute("""
                    UPDATE Lockers
                    SET status = 'Available',
                        maintenance_mode = 'OFF',
                        door_state = 'Closed',
                        updated_at = ?
                """, (now_str,))
                self.conn.commit()
            except Exception:
                pass

    def _ensure_locker_exists(
        self,
        cur: sqlite3.Cursor,
        locker_num: int,
        status: str = "Available",
        maint_mode: str = "OFF",
        ts: str | None = None,
    ):
        """Ensures a locker row exists in Lockers following the ERD schema."""
        now_ts = ts or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        st_clean = (status or "Available").strip()
        m_clean = "ON" if is_maintenance_active(st_clean, maint_mode) else "OFF"
        door_state = "Open" if st_clean.lower() == "occupied" else "Closed"
        cur.execute("""
            INSERT OR IGNORE INTO Lockers (locker_id, locker_number, status, maintenance_mode, door_state, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (locker_num, locker_num, st_clean, m_clean, door_state, now_ts))

    def has_any_admin_account(self) -> bool:
        cur = self.conn.cursor()
        cur.execute("SELECT COUNT(*) FROM Admin")
        return cur.fetchone()[0] > 0

    def authenticate_admin(self, username: str, password_or_pin: str) -> dict | None:
        """Authenticates an existing admin account."""
        u = (username or "").strip()
        p = (password_or_pin or "").strip()
        if not u or not p:
            return None
        cur = self.conn.cursor()
        cur.execute(
            "SELECT admin_id, username, password_hash, security_pin, role FROM Admin WHERE username = ?",
            (u,),
        )
        row = cur.fetchone()
        if not row:
            return None
        if verify_secret(p, row["password_hash"]) or verify_secret(p, row["security_pin"] or ""):
            return {
                "admin_id": row["admin_id"],
                "username": row["username"],
                "role": row["role"] or "admin",
            }
        return None

    def _generate_next_admin_id(self, cur: sqlite3.Cursor) -> str:
        """Auto-generates the next sequential admin_id (e.g., adm_1, adm_2, ...)."""
        cur.execute("SELECT admin_id FROM Admin")
        max_num = 0
        existing_ids = set()
        for row in cur.fetchall():
            val = str(row["admin_id"] or "").strip()
            existing_ids.add(val.lower())
            m = re.match(r"^adm_(\d+)$", val, re.IGNORECASE)
            if m:
                max_num = max(max_num, int(m.group(1)))
        next_num = max_num + 1
        candidate = f"adm_{next_num}"
        while candidate.lower() in existing_ids:
            next_num += 1
            candidate = f"adm_{next_num}"
        return candidate

    def create_admin_account(
        self,
        username: str,
        password: str,
        superuser_pin: str = "",
    ) -> dict:
        """Creates an 'admin' account with an auto-assigned admin_id (requires Superuser Security PIN)."""
        uname = (username or "").strip()
        pwd = (password or "").strip()

        if not uname or not pwd:
            raise ValueError("Username and password are both required.")
        if not verify_superuser_pin(superuser_pin):
            raise ValueError("Invalid Superuser Security PIN. Admin account creation denied.")

        pw_hash = hash_secret(pwd)

        cur = self.conn.cursor()
        cur.execute("SELECT 1 FROM Admin WHERE LOWER(username) = LOWER(?)", (uname,))
        if cur.fetchone():
            raise ValueError("An account with that username already exists.")

        aid = self._generate_next_admin_id(cur)

        cur.execute("""
            INSERT INTO Admin (admin_id, username, password_hash, security_pin, role)
            VALUES (?, ?, ?, NULL, 'admin')
        """, (aid, uname, pw_hash))
        self.conn.commit()
        return {"admin_id": aid, "username": uname, "role": "admin"}

    def list_admin_accounts(self) -> list[dict]:
        """Returns all registered admin accounts ordered by admin_id."""
        cur = self.conn.cursor()
        cur.execute("""
            SELECT admin_id, username, role
            FROM Admin
            ORDER BY admin_id ASC
        """)
        return [dict(r) for r in cur.fetchall()]

    def remove_admin_account(
        self,
        target_username_or_id: str,
        superuser_pin: str = "",
        current_admin_id: str | None = None,
    ) -> dict:
        """Removes an 'admin' account after verifying Superuser Security PIN."""
        target = (target_username_or_id or "").strip()
        if not target:
            raise ValueError("Please select or enter an Admin username or ID to remove.")
        if not verify_superuser_pin(superuser_pin):
            raise ValueError("Invalid Superuser Security PIN. Account removal denied.")

        cur = self.conn.cursor()
        cur.execute("""
            SELECT admin_id, username, role
            FROM Admin
            WHERE LOWER(username) = LOWER(?) OR LOWER(admin_id) = LOWER(?)
        """, (target, target))
        row = cur.fetchone()
        if not row:
            raise ValueError(f"Admin account '{target}' was not found.")

        if (row["role"] or "admin").strip().lower() == "superuser":
            raise ValueError("Superuser accounts cannot be removed here.")

        if current_admin_id and row["admin_id"] == current_admin_id:
            raise ValueError("You cannot remove the currently logged-in admin account.")

        removed = {
            "admin_id": row["admin_id"],
            "username": row["username"],
            "role": row["role"] or "admin",
        }

        cur.execute("PRAGMA foreign_keys = OFF;")
        try:
            cur.execute("DELETE FROM Admin WHERE admin_id = ?", (removed["admin_id"],))
            self.conn.commit()
        finally:
            cur.execute("PRAGMA foreign_keys = ON;")

        return removed

    def get_all_locker_numbers(self) -> list[int]:
        """Returns sorted locker numbers across Lockers and any loaded CSV rows."""
        nums = set(range(1, MIN_DEFAULT_LOCKERS + 1))
        cur = self.conn.cursor()
        cur.execute("SELECT locker_id, locker_number FROM Lockers")
        for r in cur.fetchall():
            n = parse_locker_number(r["locker_number"] or r["locker_id"], default=0)
            if n > 0:
                nums.add(n)
        for row in self.imported_csv_rows:
            n = parse_locker_number(row.get("Locker_Number"), default=0)
            if n > 0:
                nums.add(n)
        return sorted(nums)

    def get_locker_details(self) -> dict[int, dict]:
        """
        Returns per-locker status and maintenance state across DB / loaded CSV:
          {
            locker_number: {
              "status": str,            # e.g. "Available", "Occupied", "Maintenance"
              "maintenance_mode": "ON" | "OFF",
              "in_maintenance": bool,
              "last_maint_timestamp": str,
            }
          }
        Tracks MAINT_ON / MAINT_OFF / Maintenance status transitions in log order.
        """
        locker_nums = self.get_all_locker_numbers()
        details = {
            n: {
                "status": "Available",
                "maintenance_mode": "OFF",
                "in_maintenance": False,
                "last_maint_timestamp": "",
            }
            for n in locker_nums
        }

        cur = self.conn.cursor()
        cur.execute("""
            SELECT locker_id, locker_number, status, maintenance_mode, updated_at
            FROM Lockers
            ORDER BY locker_number ASC, locker_id ASC
        """)
        for r in cur.fetchall():
            n = parse_locker_number(r["locker_number"] or r["locker_id"], default=0)
            if n in details:
                st = (r["status"] or "Available").strip() or "Available"
                m_flag = "ON" if is_maintenance_active(st, r["maintenance_mode"]) else "OFF"
                details[n]["status"] = st
                details[n]["maintenance_mode"] = m_flag
                details[n]["in_maintenance"] = (m_flag == "ON")
                if m_flag == "ON" and r["updated_at"]:
                    details[n]["last_maint_timestamp"] = str(r["updated_at"])

        if self.imported_csv_rows:
            for row in self.imported_csv_rows:
                n = parse_locker_number(row.get("Locker_Number"), default=0)
                if n <= 0:
                    continue
                details.setdefault(
                    n,
                    {
                        "status": "Available",
                        "maintenance_mode": "OFF",
                        "in_maintenance": False,
                        "last_maint_timestamp": "",
                    },
                )
                ev = (row.get("Event") or "").strip()
                st = (row.get("Locker_Status") or "").strip()
                ts = (row.get("Timestamp") or "").strip()

                maint_toggle = is_maintenance_event(ev)
                if maint_toggle == "ON":
                    details[n]["maintenance_mode"] = "ON"
                    details[n]["in_maintenance"] = True
                    if ts:
                        details[n]["last_maint_timestamp"] = ts
                elif maint_toggle == "OFF":
                    details[n]["maintenance_mode"] = "OFF"
                    details[n]["in_maintenance"] = False
                    if ts:
                        details[n]["last_maint_timestamp"] = ts

                if st:
                    details[n]["status"] = st
                    if st.lower() == "maintenance":
                        details[n]["maintenance_mode"] = "ON"
                        details[n]["in_maintenance"] = True
                        if ts:
                            details[n]["last_maint_timestamp"] = ts
                    elif maint_toggle is None and st.lower() in ("available", "occupied"):
                        # Keep maintenance_mode unchanged unless MAINT_OFF or status == Maintenance
                        pass

        return dict(sorted(details.items()))

    def get_locker_states(self) -> dict[int, str]:
        """Returns read-only {locker_number: status} across all lockers in DB / loaded CSV."""
        details = self.get_locker_details()
        return {n: info["status"] for n, info in details.items()}

    def add_admin_log(self, admin_id: str, action: str, details: str, timestamp: str | None = None):
        ts = (timestamp or "").strip() or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = self.conn.cursor()
        cur.execute("""
            INSERT INTO Logs (admin_id, action, details, timestamp)
            VALUES (?, ?, ?, ?)
        """, (admin_id, action, details, ts))
        self.conn.commit()

    def get_admin_logs(self, limit: int = 300) -> list[dict]:
        cur = self.conn.cursor()
        cur.execute("""
            SELECT log_id, admin_id, action, details, timestamp
            FROM Logs
            ORDER BY log_id DESC
            LIMIT ?
        """, (limit,))
        return [dict(r) for r in cur.fetchall()]

    def create_report_log(
        self,
        admin_id: str,
        scope: str,
        data_source: str,
        generated_at: str | None = None,
    ) -> str:
        gen_ts = (generated_at or "").strip() or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rep_id = f"rep_{datetime.now().strftime('%Y%m%d%H%M%S')}_{int(time.time() * 1000) % 1000}"
        cur = self.conn.cursor()
        cur.execute("""
            INSERT INTO Report_Logs (report_log_id, admin_id, scope, data_source, generated_at)
            VALUES (?, ?, ?, ?, ?)
        """, (rep_id, admin_id, scope, data_source, gen_ts))
        self.conn.commit()
        return rep_id

    def load_csv_from_sd_card(self, csv_path: str) -> int:
        """Reads multi-locker activity records from an SD card CSV file following ERD fields."""
        rows_out = []
        locker_nums_seen = set()
        maint_state_by_locker: dict[int, str] = {}

        with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for idx, row in enumerate(reader, start=1):
                norm = {
                    str(k).strip().lower(): (str(v).strip() if v is not None else "")
                    for k, v in row.items()
                    if k
                }
                raw_locker = (
                    norm.get("locker_number")
                    or norm.get("locker")
                    or norm.get("locker_id")
                    or "1"
                )
                locker_num = parse_locker_number(raw_locker, default=1)
                locker_nums_seen.add(locker_num)

                qr_val = norm.get("qr_id") or ""
                sess_val = norm.get("session_token") or (qr_val[3:] if qr_val.startswith("qr_") else qr_val)
                qr_display = qr_val or (f"qr_{sess_val}" if sess_val else "")
                raw_ts = norm.get("timestamp") or ""
                ts_val = normalize_timestamp(raw_ts) or raw_ts
                event_val = norm.get("event") or norm.get("event") or "Activity"
                status_val = norm.get("locker_status") or norm.get("status") or ""

                curr_m = maint_state_by_locker.get(locker_num, "OFF")
                toggle = is_maintenance_event(event_val)
                if toggle == "ON":
                    curr_m = "ON"
                elif toggle == "OFF":
                    curr_m = "OFF"
                elif status_val.strip().lower() == "maintenance":
                    curr_m = "ON"
                maint_state_by_locker[locker_num] = curr_m

                rows_out.append({
                    "id": idx,
                    "activity_id": norm.get("activity_id") or f"act_{idx:04d}",
                    "locker_id": locker_num,
                    "Locker_Number": locker_num,
                    "Session_Token": sess_val,
                    "qr_id": qr_display,
                    "admin_id": norm.get("admin_id") or "",
                    "report_log_id": norm.get("report_log_id") or "",
                    "Timestamp": ts_val,
                    "Event": event_val,
                    "Locker_Status": status_val,
                    "Maintenance_Mode": curr_m,
                })

        # Keep imported CSV state in memory only so closing the app resets the dashboard
        self.imported_csv_rows = rows_out
        self.data_source_label = f"CSV: {os.path.basename(csv_path)}"
        return len(rows_out)

    def get_events(self, limit: int = 5000, newest_first: bool = False) -> list[dict]:
        """Returns SD card CSV rows if loaded, otherwise Locker_Activities joined with Lockers."""
        if self.imported_csv_rows:
            rows = list(reversed(self.imported_csv_rows)) if newest_first else list(self.imported_csv_rows)
            return rows[:limit]

        order_clause = "ORDER BY la.rowid DESC" if newest_first else "ORDER BY la.rowid ASC"
        cur = self.conn.cursor()
        cur.execute(f"""
            SELECT
                la.activity_id AS activity_id,
                la.locker_id AS locker_id,
                COALESCE(l.locker_number, la.locker_id) AS Locker_Number,
                COALESCE(SUBSTR(la.qr_id, 4), '') AS Session_Token,
                COALESCE(la.qr_id, '') AS qr_id,
                COALESCE(la.admin_id, '') AS admin_id,
                COALESCE(la.report_log_id, '') AS report_log_id,
                COALESCE(la.timestamp, '') AS Timestamp,
                la.event AS Event,
                COALESCE(l.status, '') AS Locker_Status,
                COALESCE(l.maintenance_mode, 'OFF') AS Maintenance_Mode
            FROM Locker_Activities la
            LEFT JOIN Lockers l ON la.locker_id = l.locker_id
            {order_clause}
            LIMIT ?
        """, (limit,))
        out = []
        for idx, r in enumerate(cur.fetchall(), start=1):
            d = dict(r)
            d["id"] = idx
            out.append(d)
        return out

    def get_latest_activities(self, locker_num: int | None = None, limit: int = 100) -> list[dict]:
        """Returns most recent activity rows (newest first), optionally filtered by a specific locker_number."""
        ordered = self.get_events(limit=10000, newest_first=True)
        if locker_num is not None:
            ordered = [r for r in ordered if parse_locker_number(r.get("Locker_Number"), default=0) == locker_num]
        return ordered[:limit]


# ==============================================================================
# MAIN DESKTOP GUI APPLICATION
# ==============================================================================
class FeVaultDesktopApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1160x660")
        self.minsize(1120, 620)
        self.configure(bg=BG_DARK)

        self.db = FeVaultDatabase("fevault_desktop.db")
        self.db.reset_session_state()
        self.protocol("WM_DELETE_WINDOW", self._on_app_close)
        self.current_admin: dict | None = None
        self.active_page = "Dashboard"

        # Unified Search query (matches timestamps, months/days/times, lockers, tokens, events, statuses)
        self.search_query = tk.StringVar(value="")
        self.quick_status_filter = tk.StringVar(value="All")
        self.activity_locker_filter = tk.StringVar(value="All Lockers")

        self._setup_styles()

        self.root_container = tk.Frame(self, bg=BG_DARK)
        self.root_container.pack(fill="both", expand=True)

        _set_windows_app_id()
        self._app_icon = apply_window_logo(self)
        self.after(50, lambda: apply_window_logo(self))
        self.show_login_screen()

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "FeVault.Treeview",
            background=TABLE_ROW_ALT1,
            foreground="#111111",
            fieldbackground=TABLE_ROW_ALT1,
            rowheight=28,
            font=("Segoe UI", 10),
        )
        style.configure(
            "FeVault.Treeview.Heading",
            background=TABLE_HEADER_BG,
            foreground="#111111",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
        )
        style.map(
            "FeVault.Treeview",
            background=[("selected", "#26438E")],
            foreground=[("selected", "#FFFFFF")],
        )

    # --------------------------------------------------------------------------
    # LOGIN, ACCOUNT CREATION & ACCOUNT REMOVAL
    # --------------------------------------------------------------------------
    def show_login_screen(self):
        self.current_admin = None
        for w in self.root_container.winfo_children():
            w.destroy()

        outer = tk.Frame(self.root_container, bg=BG_DARK)
        outer.pack(fill="both", expand=True)

        card = tk.Frame(outer, bg=BG_CARD, width=500, height=430, padx=45, pady=32)
        card.place(relx=0.5, rely=0.5, anchor="center")
        card.pack_propagate(False)

        tk.Label(
            card, text="FE-VAULT PANEL", font=("Georgia", 18), fg=TEXT_WHITE, bg=BG_CARD
        ).pack(pady=(0, 8))

        hint_text = (
            "Input your Admin account credentials"
            if self.db.has_any_admin_account()
            else "No admin account found yet — click CREATE ACCOUNT to register"
        )
        tk.Label(
            card, text=hint_text, font=("Segoe UI", 9), fg=TEXT_MUTED, bg=BG_CARD
        ).pack(pady=(0, 16))

        tk.Label(
            card, text="Username", font=("Segoe UI", 10), fg=TEXT_MUTED, bg=BG_CARD, anchor="w"
        ).pack(fill="x")
        self.ent_user = tk.Entry(
            card, font=("Segoe UI", 11), bg=BG_CARD, fg=TEXT_WHITE,
            insertbackground=TEXT_WHITE, relief="flat", bd=0
        )
        self.ent_user.pack(fill="x", pady=(2, 2))
        tk.Frame(card, bg=BORDER_CYAN, height=1).pack(fill="x", pady=(0, 14))

        tk.Label(
            card, text="Password", font=("Segoe UI", 10), fg=TEXT_MUTED, bg=BG_CARD, anchor="w"
        ).pack(fill="x")
        self.ent_pass = tk.Entry(
            card, font=("Segoe UI", 11), bg=BG_CARD, fg=TEXT_WHITE,
            insertbackground=TEXT_WHITE, relief="flat", bd=0, show="•"
        )
        self.ent_pass.pack(fill="x", pady=(2, 2))
        tk.Frame(card, bg=BORDER_CYAN, height=1).pack(fill="x", pady=(0, 18))

        self.lbl_login_err = tk.Label(card, text="", font=("Segoe UI", 9), fg=ACCENT_RED, bg=BG_CARD)
        self.lbl_login_err.pack(fill="x", pady=(0, 6))

        action_row = tk.Frame(card, bg=BG_CARD)
        action_row.pack(fill="x")

        btn_create = tk.Button(
            action_row, text="CREATE ACCOUNT", font=("Segoe UI", 8, "bold"),
            fg=TEXT_MUTED, bg=BG_CARD, activeforeground=TEXT_WHITE, activebackground=BG_BTN,
            relief="flat", padx=6, pady=4, cursor="hand2",
            command=self._open_create_account_dialog
        )
        btn_create.pack(side="left")

        btn_remove = tk.Button(
            action_row, text="REMOVE ACCOUNT", font=("Segoe UI", 8, "bold"),
            fg="#F87171", bg=BG_CARD, activeforeground=TEXT_WHITE, activebackground=BG_BTN,
            relief="flat", padx=6, pady=4, cursor="hand2",
            command=self._open_remove_account_dialog
        )
        btn_remove.pack(side="left", padx=(4, 0))

        btn_login = tk.Button(
            action_row, text="LOGIN", font=("Segoe UI", 9, "bold"),
            fg="#38BDF8", bg=BG_CARD, activeforeground=TEXT_WHITE, activebackground=BORDER_CYAN,
            relief="solid", bd=1, highlightbackground=BORDER_CYAN, padx=14, pady=4,
            cursor="hand2", command=self._handle_login
        )
        btn_login.pack(side="right")

        self.ent_user.focus_set()
        self.ent_user.bind("<Return>", lambda e: self._handle_login())
        self.ent_pass.bind("<Return>", lambda e: self._handle_login())

    def _handle_login(self):
        user = self.ent_user.get().strip()
        pwd = self.ent_pass.get().strip()
        if not user or not pwd:
            self.lbl_login_err.config(text="Please input both username and password.")
            return

        admin_rec = self.db.authenticate_admin(user, pwd)
        if not admin_rec:
            self.lbl_login_err.config(text="Invalid Admin credentials.")
            return

        self.current_admin = admin_rec
        self.db.add_admin_log(
            admin_rec["admin_id"],
            "Admin Login",
            f"Admin {admin_rec['username']} ({admin_rec['admin_id']}) signed in"
        )
        self._build_main_shell()
        self.render_dashboard()

    def _open_create_account_dialog(self):
        dlg = tk.Toplevel(self)
        dlg.title("Create Admin Account")
        dlg.geometry("420x305")
        dlg.minsize(390, 290)
        dlg.resizable(True, True)
        dlg.configure(bg=BG_CARD)
        dlg.transient(self)
        apply_window_logo(dlg)
        dlg.grab_set()

        tk.Label(
            dlg, text="Create Admin Account", font=("Segoe UI", 14, "bold"), fg=TEXT_WHITE, bg=BG_CARD
        ).pack(pady=(14, 10))

        form = tk.Frame(dlg, bg=BG_CARD, padx=26)
        form.pack(fill="both", expand=True)

        def add_field(label_text: str, show_char: str | None = None, fg_color: str = TEXT_MUTED) -> tk.Entry:
            tk.Label(
                form, text=label_text, font=("Segoe UI", 9), fg=fg_color, bg=BG_CARD, anchor="w"
            ).pack(fill="x")
            ent = tk.Entry(
                form, font=("Segoe UI", 10), bg="#1F2937", fg=TEXT_WHITE,
                insertbackground=TEXT_WHITE, relief="flat"
            )
            if show_char:
                ent.config(show=show_char)
            ent.pack(fill="x", pady=(2, 8), ipady=3)
            return ent

        ent_uname = add_field("Username")
        ent_pwd = add_field("Password", show_char="•")
        ent_super_pin = add_field("Superuser Security PIN (Authorization)", show_char="•", fg_color="#38BDF8")

        def save_account():
            try:
                created = self.db.create_admin_account(
                    username=ent_uname.get(),
                    password=ent_pwd.get(),
                    superuser_pin=ent_super_pin.get(),
                )
                actor_id = self.current_admin["admin_id"] if self.current_admin else created["admin_id"]
                self.db.add_admin_log(
                    actor_id,
                    "Account Created",
                    f"Created admin account {created['username']} ({created['admin_id']})"
                )
                messagebox.showinfo(
                    "Account Created",
                    f"Admin '{created['username']}' created.\nAssigned Admin ID: {created['admin_id']}",
                    parent=dlg,
                )
                dlg.destroy()
                if not self.current_admin and hasattr(self, "ent_user"):
                    self.show_login_screen()
            except Exception as exc:
                messagebox.showerror("Account Creation Error", str(exc), parent=dlg)

        btn_save = tk.Button(
            form, text="Save Admin Account", font=("Segoe UI", 10, "bold"),
            fg="#111111", bg=ACCENT_GREEN, relief="flat", pady=6, cursor="hand2",
            command=save_account
        )
        btn_save.pack(fill="x", pady=(8, 4))
        ent_uname.focus_set()

    def _open_remove_account_dialog(self):
        accounts = [a for a in self.db.list_admin_accounts() if (a.get("role") or "admin").lower() != "superuser"]
        if not accounts:
            messagebox.showinfo("No Accounts", "There are no removable admin accounts in the database.", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("Remove Admin Account")
        dlg.geometry("420x270")
        dlg.minsize(390, 250)
        dlg.resizable(True, True)
        dlg.configure(bg=BG_CARD)
        dlg.transient(self)
        apply_window_logo(dlg)
        dlg.grab_set()

        tk.Label(
            dlg, text="Remove Admin Account", font=("Segoe UI", 14, "bold"), fg=TEXT_WHITE, bg=BG_CARD
        ).pack(pady=(14, 10))

        form = tk.Frame(dlg, bg=BG_CARD, padx=26)
        form.pack(fill="both", expand=True)

        tk.Label(
            form, text="Select Admin Account:", font=("Segoe UI", 9), fg=TEXT_MUTED, bg=BG_CARD, anchor="w"
        ).pack(fill="x")

        choices = [f"{a['username']} ({a['admin_id']})" for a in accounts]
        selected_var = tk.StringVar(value=choices[0])
        cmb_acc = ttk.Combobox(
            form, textvariable=selected_var, values=choices, state="readonly", font=("Segoe UI", 10)
        )
        cmb_acc.pack(fill="x", pady=(2, 10), ipady=2)

        tk.Label(
            form,
            text="Superuser Security PIN (Authorization):",
            font=("Segoe UI", 9),
            fg="#38BDF8",
            bg=BG_CARD,
            anchor="w",
        ).pack(fill="x")
        ent_super_pin = tk.Entry(
            form, font=("Segoe UI", 10), bg="#1F2937", fg=TEXT_WHITE,
            insertbackground=TEXT_WHITE, relief="flat", show="•"
        )
        ent_super_pin.pack(fill="x", pady=(2, 12), ipady=3)

        def confirm_remove():
            sel = selected_var.get().strip()
            target_id = sel.split("(")[-1].rstrip(")").strip() if "(" in sel else sel
            if not target_id:
                messagebox.showerror("Selection Required", "Please select an admin account to remove.", parent=dlg)
                return

            if not messagebox.askyesno(
                "Confirm Removal",
                f"Are you sure you want to permanently remove {sel}?",
                parent=dlg,
            ):
                return

            try:
                cur_aid = self.current_admin["admin_id"] if self.current_admin else None
                removed = self.db.remove_admin_account(
                    target_username_or_id=target_id,
                    superuser_pin=ent_super_pin.get(),
                    current_admin_id=cur_aid,
                )
                if cur_aid:
                    self.db.add_admin_log(
                        cur_aid,
                        "Account Removed",
                        f"Removed admin account {removed['username']} ({removed['admin_id']})"
                    )
                messagebox.showinfo(
                    "Account Removed",
                    f"Admin '{removed['username']}' ({removed['admin_id']}) has been removed.",
                    parent=dlg,
                )
                dlg.destroy()
                if not self.current_admin and hasattr(self, "ent_user"):
                    self.show_login_screen()
            except Exception as exc:
                messagebox.showerror("Account Removal Error", str(exc), parent=dlg)

        tk.Button(
            form, text="Remove Account", font=("Segoe UI", 10, "bold"),
            fg=TEXT_WHITE, bg=ACCENT_RED, relief="flat", pady=6, cursor="hand2",
            command=confirm_remove
        ).pack(fill="x", pady=(4, 4))
        ent_super_pin.focus_set()

    # --------------------------------------------------------------------------
    # SD CARD DB & CSV ACCESS
    # --------------------------------------------------------------------------
    def _load_sd_csv(self):
        path = filedialog.askopenfilename(
            title="Select Fe-Vault CSV from SD Card",
            filetypes=[("CSV File (*.csv)", "*.csv"), ("All Files", "*.*")],
        )
        if not path:
            return
        try:
            count = self.db.load_csv_from_sd_card(path)
            self.activity_locker_filter.set("All Lockers")
            if self.current_admin:
                self.db.add_admin_log(
                    self.current_admin["admin_id"],
                    "Loaded SD Card CSV",
                    f"Loaded {count} rows from {os.path.basename(path)}"
                )
            messagebox.showinfo("SD CSV Loaded", f"Loaded {count} activity rows from:\n{path}")
            self._refresh_current_page()
        except Exception as exc:
            messagebox.showerror("Load CSV Error", f"Failed to load CSV:\n{exc}")

    def _refresh_current_page(self):
        page_map = {
            "Dashboard": self.render_dashboard,
            "Locker Activities": self.render_locker_activities,
            "Database Logs": self.render_database_logs,
            "Report Logs": self.render_report_logs,
        }
        page_map.get(self.active_page, self.render_dashboard)()

    # --------------------------------------------------------------------------
    # MAIN SHELL & NAVIGATION
    # --------------------------------------------------------------------------
    def _build_main_shell(self):
        for w in self.root_container.winfo_children():
            w.destroy()

        sidebar = tk.Frame(self.root_container, bg=BG_DARK, width=230, padx=16, pady=20)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        tk.Label(
            sidebar, text="FE-VAULT", font=("Segoe UI", 14, "bold"),
            fg=TEXT_WHITE, bg=BG_DARK, anchor="w"
        ).pack(fill="x", pady=(4, 14))

        nav_card = tk.Frame(
            sidebar, bg=BG_SIDEBAR, padx=12, pady=14,
            highlightbackground="#1E293B", highlightthickness=1
        )
        nav_card.pack(fill="x")

        self.nav_buttons = {}
        nav_items = [
            ("Dashboard", self.render_dashboard),
            ("Locker Activities", self.render_locker_activities),
            ("Database Logs", self.render_database_logs),
            ("Report Logs", self.render_report_logs),
        ]

        for label_text, callback in nav_items:
            row = tk.Frame(
                nav_card, bg=BG_BTN, highlightbackground=BORDER_CYAN, highlightthickness=1,
                height=38, cursor="hand2"
            )
            row.pack(fill="x", pady=5)
            row.pack_propagate(False)

            dot = tk.Label(row, text="●", font=("Segoe UI", 11), fg=BG_BTN, bg=BG_BTN, width=2)
            dot.pack(side="left", padx=(6, 2))

            lbl = tk.Label(
                row, text=label_text, font=("Segoe UI", 10, "bold"),
                fg=TEXT_WHITE, bg=BG_BTN, anchor="w"
            )
            lbl.pack(side="left", fill="both", expand=True)

            for widget in (row, dot, lbl):
                widget.bind("<Button-1>", lambda e, cb=callback: cb())

            self.nav_buttons[label_text] = (row, dot, lbl)

        tk.Button(
            nav_card, text="Load SD CSV (.csv)", font=("Segoe UI", 9, "bold"),
            fg="#38BDF8", bg=BG_BTN, activeforeground=TEXT_WHITE, activebackground=BG_BTN_ACTIVE,
            relief="solid", bd=1, highlightbackground=BORDER_CYAN, pady=5, padx=10,
            cursor="hand2", command=self._load_sd_csv
        ).pack(fill="x", pady=(10, 4))

        tk.Button(
            nav_card, text="Create Account", font=("Segoe UI", 9, "bold"),
            fg=ACCENT_GREEN, bg=BG_BTN, activeforeground=TEXT_WHITE, activebackground=BG_BTN_ACTIVE,
            relief="solid", bd=1, highlightbackground=BORDER_CYAN, pady=5, padx=10,
            cursor="hand2", command=self._open_create_account_dialog
        ).pack(fill="x", pady=(0, 4))

        tk.Button(
            nav_card, text="Remove Account", font=("Segoe UI", 9, "bold"),
            fg="#F87171", bg=BG_BTN, activeforeground=TEXT_WHITE, activebackground=BG_BTN_ACTIVE,
            relief="solid", bd=1, highlightbackground=BORDER_CYAN, pady=5, padx=10,
            cursor="hand2", command=self._open_remove_account_dialog
        ).pack(fill="x", pady=(0, 8))

        tk.Button(
            nav_card, text="Logout", font=("Segoe UI", 10, "bold"),
            fg=ACCENT_RED, bg=BG_BTN, activeforeground=TEXT_WHITE, activebackground=ACCENT_RED,
            relief="solid", bd=1, highlightbackground=BORDER_CYAN, pady=5, padx=22,
            cursor="hand2", command=self._handle_logout
        ).pack(pady=(4, 2))

        right_shell = tk.Frame(self.root_container, bg=BG_DARK, padx=20, pady=20)
        right_shell.pack(side="right", fill="both", expand=True)

        top_bar = tk.Frame(right_shell, bg=BG_DARK)
        top_bar.pack(fill="x")

        self.lbl_page_title = tk.Label(
            top_bar, text="Dashboard", font=("Georgia", 22, "bold"),
            fg=TEXT_WHITE, bg=BG_DARK
        )
        self.lbl_page_title.pack(side="left", pady=(6, 0))

        adm_tag = (
            f"ADMIN ({self.current_admin['username']} | {self.current_admin['admin_id']})"
            if self.current_admin else "ADMIN"
        )
        tk.Label(
            top_bar, text=adm_tag, font=("Segoe UI", 9, "bold"),
            fg=TEXT_WHITE, bg=BG_DARK
        ).pack(side="right", pady=(12, 0))

        self.content_area = tk.Frame(right_shell, bg=BG_DARK)
        self.content_area.pack(fill="both", expand=True, pady=(14, 0))

    def _set_active_nav(self, page_name: str):
        self.active_page = page_name
        if page_name == "Database Logs":
            self.lbl_page_title.config(text="Logs")
        elif page_name == "Report Logs":
            self.lbl_page_title.config(text="Report Generation Panel")
        else:
            self.lbl_page_title.config(text=page_name)

        for name, (row, dot, lbl) in self.nav_buttons.items():
            if name == page_name:
                row.config(bg=BG_BTN_ACTIVE)
                dot.config(fg=ACCENT_GREEN, bg=BG_BTN_ACTIVE)
                lbl.config(bg=BG_BTN_ACTIVE)
            else:
                row.config(bg=BG_BTN)
                dot.config(fg=BG_BTN, bg=BG_BTN)
                lbl.config(bg=BG_BTN)

    def _clear_content(self):
        for w in self.content_area.winfo_children():
            w.destroy()

    def _handle_logout(self):
        if self.current_admin:
            self.db.add_admin_log(
                self.current_admin["admin_id"],
                "Admin Logout",
                f"Account {self.current_admin['username']} logged out"
            )
        self.db.reset_session_state()
        self.activity_locker_filter.set("All Lockers")
        self.search_query.set("")
        self.quick_status_filter.set("All")
        self.show_login_screen()

    def _on_app_close(self):
        self.db.reset_session_state()
        if self.db.conn:
            try:
                self.db.conn.close()
            except Exception:
                pass
        self.destroy()

    # --------------------------------------------------------------------------
    # DASHBOARD (READ-ONLY MULTI-LOCKER BAY + MAINTENANCE MODE VISIBILITY)
    # --------------------------------------------------------------------------
    def render_dashboard(self):
        self._set_active_nav("Dashboard")
        self._clear_content()

        details = self.db.get_locker_details()
        locker_nums = list(details.keys())
        total_cnt = len(locker_nums)
        maint_lockers = [n for n, info in details.items() if info["in_maintenance"]]
        maint_cnt = len(maint_lockers)
        avail_cnt = sum(
            1 for info in details.values()
            if not info["in_maintenance"] and info["status"].lower() == "available"
        )
        occ_cnt = sum(
            1 for info in details.values()
            if not info["in_maintenance"] and info["status"].lower() == "occupied"
        )

        panel = tk.Frame(self.content_area, bg=BG_PANEL_GRAY, padx=22, pady=20)
        panel.pack(fill="both", expand=True)

        kpi_row = tk.Frame(panel, bg=BG_PANEL_GRAY)
        kpi_row.pack(fill="x", pady=(0, 10))

        cards_spec = [
            ("Total Lockers:", str(total_cnt), ACCENT_BLUE, TEXT_WHITE),
            ("Available:", str(avail_cnt), ACCENT_GREEN, "#111111"),
            ("Occupied:", str(occ_cnt), ACCENT_RED, TEXT_WHITE),
            ("Maintenance:", str(maint_cnt), ACCENT_YELLOW, "#111111"),
        ]

        for idx, (title, val, bg_c, fg_c) in enumerate(cards_spec):
            c = tk.Frame(
                kpi_row, bg=bg_c, height=90, padx=14, pady=10,
                highlightbackground="#222222", highlightthickness=1
            )
            c.pack(side="left", fill="both", expand=True, padx=(0 if idx == 0 else 10, 0))
            c.pack_propagate(False)
            tk.Label(c, text=title, font=("Segoe UI", 12), fg=fg_c, bg=bg_c).pack(pady=(2, 4))
            tk.Label(c, text=val, font=("Segoe UI", 16, "bold"), fg=fg_c, bg=bg_c).pack()

        # Explicit Maintenance Mode Banner showing which lockers are currently in Maintenance Mode
        maint_banner_text = (
            f"MAINTENANCE MODE ACTIVE: Lockers {', '.join(f'#{n}' for n in maint_lockers)}"
            if maint_lockers
            else "MAINTENANCE MODE: None active across lockers"
        )
        maint_banner_fg = "#FDE047" if maint_lockers else "#E2E8F0"
        tk.Label(
            panel,
            text=maint_banner_text,
            font=("Segoe UI", 9, "bold"),
            fg=maint_banner_fg,
            bg="#111827",
            padx=12,
            pady=6,
            anchor="w",
        ).pack(fill="x", pady=(0, 12))

        bottom_row = tk.Frame(panel, bg=BG_PANEL_GRAY)
        bottom_row.pack(fill="both", expand=True)

        bay_box = tk.Frame(bottom_row, bg="#000000", padx=18, pady=14, width=410)
        bay_box.pack(side="left", fill="both", expand=True, padx=(0, 14))

        tk.Label(
            bay_box, text="  Locker Status Bay  ", font=("Segoe UI", 11, "bold"),
            fg=TEXT_WHITE, bg=ACCENT_BLUE, pady=4, padx=12
        ).pack(anchor="w", pady=(0, 12))

        grid_frame = tk.Frame(bay_box, bg="#000000")
        grid_frame.pack(fill="both", expand=True)

        for idx, n in enumerate(locker_nums):
            r = idx // 2
            c = idx % 2
            info = details[n]
            in_maint = info["in_maintenance"]
            st = info["status"].lower()
            dot_col = ACCENT_YELLOW if in_maint else (ACCENT_GREEN if st == "available" else ACCENT_RED)
            mode_badge = "MAINT ON" if in_maint else info["status"]

            cell = tk.Frame(grid_frame, bg="#000000", pady=6)
            cell.grid(row=r, column=c, sticky="w", padx=(6, 20))

            tk.Label(
                cell, text=str(n), font=("Segoe UI", 11, "bold"),
                fg="#000000", bg="#FFFFFF", width=3, pady=2
            ).pack(side="left")

            tk.Label(cell, text=" - ", font=("Segoe UI", 11, "bold"), fg=TEXT_WHITE, bg="#000000").pack(side="left")
            tk.Label(cell, text="●", font=("Segoe UI", 16), fg=dot_col, bg="#000000").pack(side="left")
            tk.Label(
                cell,
                text=f" {mode_badge}",
                font=("Segoe UI", 9, "bold"),
                fg=ACCENT_YELLOW if in_maint else TEXT_MUTED,
                bg="#000000",
            ).pack(side="left")

        leg_frame = tk.Frame(bay_box, bg="#000000")
        leg_frame.pack(anchor="w", pady=(8, 2))
        tk.Label(leg_frame, text="Legend:  ", font=("Segoe UI", 9), fg=TEXT_WHITE, bg="#000000").pack(side="left")
        for col, txt in [(ACCENT_GREEN, "Avail   "), (ACCENT_RED, "Occupied   "), (ACCENT_YELLOW, "Maint ON")]:
            tk.Label(leg_frame, text="●", font=("Segoe UI", 12), fg=col, bg="#000000").pack(side="left")
            tk.Label(leg_frame, text=txt, font=("Segoe UI", 9), fg=TEXT_WHITE, bg="#000000").pack(side="left")

        tk.Label(
            bay_box,
            text="Status changes are set directly on the locker panel.",
            font=("Segoe UI", 8, "italic"),
            fg=TEXT_MUTED,
            bg="#000000",
            anchor="w",
        ).pack(fill="x", pady=(4, 0))

        act_box = tk.Frame(bottom_row, bg="#000000", padx=18, pady=14)
        act_box.pack(side="right", fill="both", expand=True)

        tk.Label(
            act_box, text="Recent Locker Activity", font=("Segoe UI", 14),
            fg=TEXT_WHITE, bg="#000000", anchor="w"
        ).pack(fill="x", pady=(0, 8))

        white_card = tk.Frame(act_box, bg="#FFFFFF", padx=16, pady=12)
        white_card.pack(fill="both", expand=True)

        recent_events = self.db.get_latest_activities(limit=5)
        if not recent_events:
            tk.Label(
                white_card, text="• No locker events recorded yet.",
                font=("Segoe UI", 11), fg="#333333", bg="#FFFFFF", anchor="w"
            ).pack(fill="x", pady=4)
        else:
            for ev in recent_events:
                row_f = tk.Frame(white_card, bg="#FFFFFF")
                row_f.pack(fill="x", pady=3)
                ev_name = ev["Event"] or ""
                maint_tag = " [MAINT ON]" if is_maintenance_event(ev_name) == "ON" else (" [MAINT OFF]" if is_maintenance_event(ev_name) == "OFF" else "")
                ev_label = f"• Locker {ev['Locker_Number']} (lkc_{ev['Locker_Number']}) — {ev_name}{maint_tag}"
                ts_val = ev["Timestamp"] or ""
                ts_short = ts_val[-8:-3] if len(ts_val) >= 16 else (ts_val or "--")
                tk.Label(row_f, text=ev_label, font=("Segoe UI", 10), fg="#111111", bg="#FFFFFF").pack(side="left")
                tk.Label(row_f, text=ts_short, font=("Segoe UI", 10), fg="#111111", bg="#FFFFFF").pack(side="right")

        link_lbl = tk.Label(
            white_card, text="View All Locker Activities >>",
            font=("Segoe UI", 11, "underline"), fg="#3B3B8F", bg="#FFFFFF", cursor="hand2"
        )
        link_lbl.pack(side="bottom", anchor="w", pady=(8, 0))
        link_lbl.bind("<Button-1>", lambda e: self.render_locker_activities())

    # --------------------------------------------------------------------------
    # LOCKER ACTIVITIES (FULL-WIDTH NON-RESIZABLE TABLE + LOCKER FILTER + MAINT)
    # --------------------------------------------------------------------------
    def render_locker_activities(self):
        self._set_active_nav("Locker Activities")
        self._clear_content()

        panel = tk.Frame(self.content_area, bg=BG_PANEL_GRAY, padx=16, pady=14)
        panel.pack(fill="both", expand=True)

        preview_bar = tk.Frame(panel, bg="#111827", padx=10, pady=8)
        preview_bar.pack(fill="x", pady=(0, 8))

        controls_right = tk.Frame(preview_bar, bg="#111827")
        controls_right.pack(side="right")

        tk.Label(
            controls_right, text="Locker:", font=("Segoe UI", 9, "bold"),
            fg=TEXT_WHITE, bg="#111827"
        ).pack(side="left", padx=(4, 4))

        locker_choices = ["All Lockers"] + [f"lkc_{n}" for n in self.db.get_all_locker_numbers()]
        if self.activity_locker_filter.get() not in locker_choices:
            self.activity_locker_filter.set("All Lockers")

        cmb_locker = ttk.Combobox(
            controls_right,
            textvariable=self.activity_locker_filter,
            values=locker_choices,
            width=11,
            state="readonly",
        )
        cmb_locker.pack(side="left", padx=(0, 6))
        cmb_locker.bind("<<ComboboxSelected>>", lambda e: self._refresh_activity_preview())

        tk.Button(
            controls_right, text="Refresh", font=("Segoe UI", 9, "bold"),
            fg="#111111", bg=ACCENT_GREEN, relief="flat", padx=8, pady=2,
            cursor="hand2", command=self._refresh_activity_preview
        ).pack(side="left")

        self.lbl_activity_preview = tk.Label(
            preview_bar,
            text="",
            font=("Consolas", 9, "bold"),
            fg="#38BDF8",
            bg="#111827",
            anchor="w",
        )
        self.lbl_activity_preview.pack(side="left", fill="x", expand=True)

        cols = ("activity_id", "locker_id", "qr_id", "event", "timestamp", "status", "maint_mode")
        tree_wrap = tk.Frame(panel, bg="#FFFFFF")
        tree_wrap.pack(fill="both", expand=True)

        self.activity_tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", style="FeVault.Treeview")
        lock_treeview_columns(self.activity_tree)

        headings = {
            "activity_id": "activity_id",
            "locker_id": "locker_id",
            "qr_id": "qr_id",
            "event": "event",
            "timestamp": "timestamp",
            "status": "locker_status",
            "maint_mode": "maintenance_mode",
        }
        widths = {
            "activity_id": 110,
            "locker_id": 90,
            "qr_id": 135,
            "event": 135,
            "timestamp": 175,
            "status": 115,
            "maint_mode": 135,
        }

        for c in cols:
            self.activity_tree.heading(c, text=headings[c])
            self.activity_tree.column(c, width=widths[c], minwidth=65, stretch=True, anchor="center")

        self.activity_tree.tag_configure("odd", background=TABLE_ROW_ALT1)
        self.activity_tree.tag_configure("even", background=TABLE_ROW_ALT2)
        self.activity_tree.tag_configure("maint_row", background="#FDE68A", foreground="#111111")

        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.activity_tree.yview)
        self.activity_tree.configure(yscrollcommand=vsb.set)

        self.activity_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._refresh_activity_preview()

    def _refresh_activity_preview(self):
        if not hasattr(self, "activity_tree") or not self.activity_tree.winfo_exists():
            return

        selected = self.activity_locker_filter.get().strip()
        locker_num = None if selected == "All Lockers" else parse_locker_number(selected, default=0)
        rows = self.db.get_latest_activities(locker_num=locker_num if locker_num else None, limit=300)
        details = self.db.get_locker_details()

        maint_note = ""
        if locker_num and locker_num in details:
            m_state = details[locker_num]["maintenance_mode"]
            maint_note = f" | Maint: {m_state}"

        self.lbl_activity_preview.config(
            text=f"LATEST FIRST | {self.db.data_source_label} | {selected}{maint_note} ({len(rows)} rows)"
        )

        for item in self.activity_tree.get_children():
            self.activity_tree.delete(item)

        if not rows:
            self.activity_tree.insert(
                "", "end",
                values=("-", selected, "-", "No activity records", "--", "-", "OFF"),
                tags=("odd",),
            )
            return

        for idx, ev in enumerate(rows):
            l_num = parse_locker_number(ev.get("Locker_Number"), default=1)
            ev_name = ev.get("Event") or "-"
            st_val = ev.get("Locker_Status") or "-"
            m_mode = ev.get("Maintenance_Mode") or ("ON" if is_maintenance_active(st_val) else "OFF")
            if is_maintenance_event(ev_name) == "ON" or is_maintenance_active(st_val, m_mode):
                tag = "maint_row"
            else:
                tag = "odd" if idx % 2 == 0 else "even"

            self.activity_tree.insert(
                "",
                "end",
                values=(
                    ev.get("activity_id") or f"act_{ev['id']:04d}",
                    f"lkc_{l_num}",
                    ev.get("qr_id") or "-",
                    ev_name,
                    ev.get("Timestamp") or "--",
                    st_val,
                    m_mode,
                ),
                tags=(tag,),
            )

    # --------------------------------------------------------------------------
    # DATABASE LOGS (FULL-WIDTH NON-RESIZABLE TABLE)
    # --------------------------------------------------------------------------
    def render_database_logs(self):
        self._set_active_nav("Database Logs")
        self._clear_content()

        cols = ("log_id", "admin_id", "action", "details", "timestamp")
        tree = ttk.Treeview(self.content_area, columns=cols, show="headings", style="FeVault.Treeview")
        lock_treeview_columns(tree)

        widths = {"log_id": 90, "admin_id": 120, "action": 165, "details": 320, "timestamp": 175}
        for c in cols:
            tree.heading(c, text=c)
            tree.column(
                c,
                width=widths[c],
                minwidth=75,
                stretch=True,
                anchor="center" if c != "details" else "w",
            )

        tree.tag_configure("odd", background=TABLE_ROW_ALT1)
        tree.tag_configure("even", background=TABLE_ROW_ALT2)

        logs = self.db.get_admin_logs(limit=300)
        for idx, lg in enumerate(logs):
            tag = "odd" if idx % 2 == 0 else "even"
            tree.insert("", "end", values=(
                f"{lg['log_id']:04d}",
                lg["admin_id"],
                lg["action"],
                lg["details"],
                lg["timestamp"],
            ), tags=(tag,))

        sb = ttk.Scrollbar(self.content_area, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

    # --------------------------------------------------------------------------
    # REPORT LOGS (UNIFIED SEARCH + QUICK FILTER CHIPS)
    # --------------------------------------------------------------------------
    def render_report_logs(self):
        self._set_active_nav("Report Logs")
        self._clear_content()

        panel = tk.Frame(self.content_area, bg=BG_PANEL_GRAY, padx=22, pady=18)
        panel.pack(fill="both", expand=True)

        search_card = tk.Frame(panel, bg="#1B2432", padx=14, pady=12)
        search_card.pack(fill="x", pady=(0, 12))

        top_search_row = tk.Frame(search_card, bg="#1B2432")
        top_search_row.pack(fill="x")

        tk.Label(
            top_search_row, text="Search:", font=("Segoe UI", 11, "bold"),
            fg=TEXT_WHITE, bg="#1B2432"
        ).pack(side="left", padx=(0, 10))

        self.ent_search = tk.Entry(
            top_search_row,
            textvariable=self.search_query,
            font=("Segoe UI", 11),
            bg="#0F172A",
            fg=TEXT_WHITE,
            insertbackground="#38BDF8",
            relief="flat",
        )
        self.ent_search.pack(side="left", fill="x", expand=True, ipady=5, padx=(0, 10))

        self.btn_clear_search = tk.Button(
            top_search_row, text="Clear", font=("Segoe UI", 9, "bold"),
            fg=TEXT_WHITE, bg=BG_BTN, activeforeground=TEXT_WHITE, activebackground=BG_BTN_ACTIVE,
            relief="flat", padx=12, pady=5, cursor="hand2",
            command=self._clear_search_filter
        )
        self.btn_clear_search.pack(side="left")

        chip_row = tk.Frame(search_card, bg="#1B2432")
        chip_row.pack(fill="x", pady=(8, 0))

        tk.Label(
            chip_row, text="Quick Filter:", font=("Segoe UI", 9, "bold"),
            fg=TEXT_MUTED, bg="#1B2432"
        ).pack(side="left", padx=(0, 8))

        self.chip_buttons: dict[str, tk.Button] = {}
        chips_spec = [
            ("All", "#38BDF8", "#0F172A"),
            ("Maint ON", ACCENT_YELLOW, "#111111"),
            ("Available", ACCENT_GREEN, "#111111"),
            ("Occupied", ACCENT_RED, TEXT_WHITE),
        ]
        for label, active_bg, active_fg in chips_spec:
            btn = tk.Button(
                chip_row,
                text=label,
                font=("Segoe UI", 8, "bold"),
                relief="flat",
                padx=10,
                pady=3,
                cursor="hand2",
                command=lambda val=label: self._set_quick_status_filter(val),
            )
            btn.pack(side="left", padx=(0, 6))
            self.chip_buttons[label] = (btn, active_bg, active_fg)

        self._update_chip_styles()

        tk.Label(
            search_card,
            text="Tip: Search by date/time (e.g. 2026-11, 11-25, 14:30), locker (1 or lkc_1), token, or event • Esc to reset",
            font=("Segoe UI", 8),
            fg=TEXT_MUTED,
            bg="#1B2432",
            anchor="w",
        ).pack(fill="x", pady=(6, 0))

        self.ent_search.bind("<KeyRelease>", lambda e: self._preview_report())
        self.ent_search.bind("<Return>", lambda e: self._preview_report())
        self.ent_search.bind("<Escape>", lambda e: self._clear_search_filter())
        self.ent_search.focus_set()

        btn_row = tk.Frame(panel, bg=BG_PANEL_GRAY)
        btn_row.pack(fill="x", pady=(0, 12))

        tk.Button(
            btn_row, text="Generate & Export CSV", font=("Segoe UI", 10, "bold"),
            fg="#0F172A", bg="#FFFFFF", activeforeground="#000000", activebackground="#E2E8F0",
            relief="flat", padx=18, pady=6, cursor="hand2",
            command=self._export_report_csv
        ).pack(side="right")

        preview_outer = tk.Frame(panel, bg="#FFFFFF", padx=10, pady=8)
        preview_outer.pack(fill="both", expand=True)

        self.lbl_preview_summary = tk.Label(
            preview_outer,
            text="",
            font=("Consolas", 9, "bold"),
            fg="#38BDF8",
            bg="#111827",
            padx=10,
            pady=6,
            anchor="w",
        )
        self.lbl_preview_summary.pack(fill="x", pady=(0, 6))

        db_cols = ("id", "Locker_Number", "Session_Token", "Timestamp", "Event", "Locker_Status", "Maintenance_Mode")
        tree_wrap = tk.Frame(preview_outer, bg="#FFFFFF")
        tree_wrap.pack(fill="both", expand=True)

        self.preview_tree = ttk.Treeview(tree_wrap, columns=db_cols, show="headings", style="FeVault.Treeview")
        lock_treeview_columns(self.preview_tree)

        col_widths = {
            "id": 55,
            "Locker_Number": 110,
            "Session_Token": 125,
            "Timestamp": 165,
            "Event": 125,
            "Locker_Status": 115,
            "Maintenance_Mode": 125,
        }
        for c in db_cols:
            self.preview_tree.heading(c, text=c)
            self.preview_tree.column(c, width=col_widths[c], minwidth=55, stretch=True, anchor="center")

        self.preview_tree.tag_configure("odd", background=TABLE_ROW_ALT1)
        self.preview_tree.tag_configure("even", background=TABLE_ROW_ALT2)
        self.preview_tree.tag_configure("maint_row", background="#FDE68A", foreground="#111111")

        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.preview_tree.yview)
        self.preview_tree.configure(yscrollcommand=vsb.set)

        self.preview_tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._preview_report()

    def _update_chip_styles(self):
        if not hasattr(self, "chip_buttons"):
            return
        current = self.quick_status_filter.get()
        for label, (btn, active_bg, active_fg) in self.chip_buttons.items():
            if label == current:
                btn.config(bg=active_bg, fg=active_fg, activebackground=active_bg, activeforeground=active_fg)
            else:
                btn.config(bg="#0F172A", fg=TEXT_MUTED, activebackground=BG_BTN_ACTIVE, activeforeground=TEXT_WHITE)

    def _set_quick_status_filter(self, chip_value: str):
        self.quick_status_filter.set(chip_value)
        self._update_chip_styles()
        self._preview_report()

    def _clear_search_filter(self):
        self.search_query.set("")
        self.quick_status_filter.set("All")
        self._update_chip_styles()
        if hasattr(self, "ent_search") and self.ent_search.winfo_exists():
            self.ent_search.focus_set()
        self._preview_report()

    def _get_filtered_report_rows(self) -> list[dict]:
        raw_rows = self.db.get_events(limit=5000, newest_first=True)
        chip = self.quick_status_filter.get().strip()
        query = self.search_query.get().strip().lower()
        terms = [t for t in query.split() if t]

        filtered = []
        for r in raw_rows:
            ev_name = (r.get("Event") or "").strip()
            st_val = (r.get("Locker_Status") or "").strip()
            m_mode = (r.get("Maintenance_Mode") or ("ON" if is_maintenance_active(st_val) else "OFF")).strip().upper()

            if chip == "Maint ON":
                if not (m_mode == "ON" or is_maintenance_event(ev_name) == "ON" or is_maintenance_active(st_val, m_mode)):
                    continue
            elif chip == "Available":
                if st_val.lower() != "available":
                    continue
            elif chip == "Occupied":
                if st_val.lower() != "occupied":
                    continue

            if terms:
                locker_num_str = str(r.get("Locker_Number") or "").strip().lower()
                locker_alias = f"lkc_{locker_num_str}" if locker_num_str else ""
                searchable_blob = " ".join([
                    locker_num_str,
                    locker_alias,
                    str(r.get("Session_Token") or "").lower(),
                    str(r.get("qr_id") or "").lower(),
                    str(r.get("Timestamp") or "").lower(),
                    ev_name.lower(),
                    st_val.lower(),
                    m_mode.lower(),
                    str(r.get("admin_id") or "").lower(),
                ])
                if not all(term in searchable_blob for term in terms):
                    continue

            filtered.append(r)
        return filtered

    def _build_filter_label(self) -> str:
        parts = []
        chip = self.quick_status_filter.get().strip()
        if chip and chip != "All":
            parts.append(f"Status={chip}")
        q = self.search_query.get().strip()
        if q:
            parts.append(f'Search="{q}"')
        return " | ".join(parts) if parts else "All"

    def _preview_report(self):
        if not hasattr(self, "preview_tree") or not self.preview_tree.winfo_exists():
            return
        rows = self._get_filtered_report_rows()
        filter_desc = self._build_filter_label()
        self.lbl_preview_summary.config(
            text=f"{self.db.data_source_label}  |  Latest First  |  Rows: {len(rows)}  |  Filter: {filter_desc}"
        )

        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)

        if not rows:
            self.preview_tree.insert(
                "",
                "end",
                values=("", "", "No matching rows", filter_desc, "", "", ""),
                tags=("odd",),
            )
            return

        for idx, r in enumerate(rows[:300], start=1):
            ev_name = r.get("Event") or ""
            st_val = r.get("Locker_Status") or ""
            m_mode = r.get("Maintenance_Mode") or ("ON" if is_maintenance_active(st_val) else "OFF")
            if is_maintenance_event(ev_name) == "ON" or is_maintenance_active(st_val, m_mode):
                tag = "maint_row"
            else:
                tag = "odd" if idx % 2 == 1 else "even"

            self.preview_tree.insert(
                "",
                "end",
                values=(
                    idx,
                    r.get("Locker_Number", ""),
                    r.get("Session_Token") if r.get("Session_Token") else "NULL",
                    r.get("Timestamp") if r.get("Timestamp") else "NULL",
                    ev_name,
                    st_val,
                    m_mode,
                ),
                tags=(tag,),
            )

    def _export_report_csv(self):
        rows = self._get_filtered_report_rows()
        if not rows:
            messagebox.showwarning("No Data", "There are no activity rows to export for the current filter.")
            return
        if not self.current_admin:
            messagebox.showwarning("Admin Required", "Please sign in with an admin account first.")
            return

        scope_val = self._build_filter_label()
        admin_id = self.current_admin["admin_id"]

        default_name = f"fevault_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        save_path = filedialog.asksaveasfilename(
            title="Export Fe-Vault Report CSV",
            initialfile=default_name,
            defaultextension=".csv",
            filetypes=[("CSV File (*.csv)", "*.csv")],
        )
        if not save_path:
            return

        try:
            rep_id = self.db.create_report_log(
                admin_id=admin_id, scope=scope_val, data_source=self.db.data_source_label
            )
            with open(save_path, "w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["report_log_id", "id", "Locker_Number", "Session_Token", "Timestamp", "Event", "Locker_Status", "Maintenance_Mode"])
                for idx, r in enumerate(rows, start=1):
                    st_val = r.get("Locker_Status") or ""
                    m_mode = r.get("Maintenance_Mode") or ("ON" if is_maintenance_active(st_val) else "OFF")
                    writer.writerow([
                        rep_id,
                        idx,
                        r["Locker_Number"],
                        r["Session_Token"],
                        r["Timestamp"],
                        r["Event"],
                        st_val,
                        m_mode,
                    ])

            self.db.add_admin_log(
                admin_id,
                "Report Exported",
                f"[{rep_id}] Exported {len(rows)} rows ({scope_val}) to {os.path.basename(save_path)}"
            )
            messagebox.showinfo("Export Complete", f"Report ID: {rep_id}\nExported {len(rows)} rows to:\n{save_path}")
        except Exception as exc:
            messagebox.showerror("Export Error", f"Failed to export CSV:\n{exc}")


if __name__ == "__main__":
    app = FeVaultDesktopApp()
    app.mainloop()
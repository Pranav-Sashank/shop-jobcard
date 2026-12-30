"""SQLite persistence for job cards, customer emails, and app settings."""

from __future__ import annotations

import datetime as dt
import json
import sqlite3
import threading
from pathlib import Path
from typing import Any


class ShopDatabase:
    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self._lock = threading.RLock()
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._lock, self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS jobcards (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    j_no TEXT NOT NULL,
                    date_iso TEXT NOT NULL,
                    time_in TEXT DEFAULT '',
                    time_out TEXT DEFAULT '',
                    name TEXT DEFAULT '',
                    address TEXT DEFAULT '',
                    email TEXT DEFAULT '',
                    mobile TEXT DEFAULT '',
                    vehicle_make_model TEXT DEFAULT '',
                    company TEXT DEFAULT '',
                    vehicle TEXT DEFAULT '',
                    regn_no TEXT DEFAULT '',
                    odometer_reading TEXT DEFAULT '',
                    avg_kms_day TEXT DEFAULT '',
                    tyres TEXT DEFAULT '',
                    fuel_level TEXT DEFAULT '',
                    other_observations TEXT DEFAULT '',
                    checklist_json TEXT DEFAULT '{}',
                    services_json TEXT DEFAULT '{}',
                    internal_json TEXT DEFAULT '{}',
                    status TEXT DEFAULT 'OPEN',
                    excel_row INTEGER,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_jobcards_jno ON jobcards(j_no);
                CREATE INDEX IF NOT EXISTS idx_jobcards_mobile ON jobcards(mobile);
                CREATE INDEX IF NOT EXISTS idx_jobcards_status ON jobcards(status);

                CREATE TABLE IF NOT EXISTS customer_emails (
                    mobile TEXT PRIMARY KEY,
                    email TEXT DEFAULT '',
                    name TEXT DEFAULT '',
                    address TEXT DEFAULT '',
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS gsheet_outbox (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    op TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    attempts INTEGER DEFAULT 0,
                    last_error TEXT DEFAULT '',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS quotations (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    quotation_no TEXT NOT NULL,
                    date_iso TEXT NOT NULL,
                    name TEXT DEFAULT '',
                    vehicle_no TEXT DEFAULT '',
                    care_of TEXT DEFAULT '',
                    gst_pct REAL DEFAULT 18,
                    items_json TEXT DEFAULT '[]',
                    total_qty REAL DEFAULT 0,
                    subtotal_amount REAL DEFAULT 0,
                    sgst_total REAL DEFAULT 0,
                    cgst_total REAL DEFAULT 0,
                    rounded REAL DEFAULT 0,
                    grand_total REAL DEFAULT 0,
                    amount_words TEXT DEFAULT '',
                    terms_json TEXT DEFAULT '[]',
                    action_type TEXT DEFAULT 'PRINT',
                    gsheet_row INTEGER,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_quotations_qno ON quotations(quotation_no);
                CREATE INDEX IF NOT EXISTS idx_quotations_date ON quotations(date_iso);
                """
            )
            existing_cols = {
                row["name"]
                for row in conn.execute("PRAGMA table_info(jobcards)").fetchall()
            }
            extra_cols = [
                ("vehicle_purchase_date", "TEXT DEFAULT ''"),
                ("current_tyre_size", "TEXT DEFAULT ''"),
                ("current_fitted_brand", "TEXT DEFAULT ''"),
                ("current_fitment_date", "TEXT DEFAULT ''"),
                ("odometer_at_fitment", "TEXT DEFAULT ''"),
                ("kms_covered", "TEXT DEFAULT ''"),
                ("new_fitment_date", "TEXT DEFAULT ''"),
                ("new_tyre_size", "TEXT DEFAULT ''"),
                ("new_brand_fitted", "TEXT DEFAULT ''"),
            ]
            for col_name, col_def in extra_cols:
                if col_name not in existing_cols:
                    conn.execute(f"ALTER TABLE jobcards ADD COLUMN {col_name} {col_def}")

    def get_setting(self, key: str, default: str = "") -> str:
        with self._lock, self._connect() as conn:
            row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
            return row["value"] if row else default

    def set_setting(self, key: str, value: str) -> None:
        with self._lock, self._connect() as conn:
            conn.execute(
                "INSERT INTO settings (key, value) VALUES (?, ?) "
                "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                (key, value),
            )

    def enqueue_outbox(self, op: str, payload: dict[str, Any]) -> int:
        now = dt.datetime.now().isoformat(timespec="seconds")
        with self._lock, self._connect() as conn:
            cur = conn.execute(
                "INSERT INTO gsheet_outbox (op, payload_json, attempts, last_error, created_at) VALUES (?, ?, 0, '', ?)",
                (op, json.dumps(payload), now),
            )
            return int(cur.lastrowid)

    def peek_outbox(self) -> dict[str, Any] | None:
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT id, op, payload_json, attempts, last_error, created_at FROM gsheet_outbox ORDER BY id ASC LIMIT 1"
            ).fetchone()
            if not row:
                return None
            return {
                "id": row["id"],
                "op": row["op"],
                "payload": json.loads(row["payload_json"] or "{}"),
                "attempts": row["attempts"],
                "last_error": row["last_error"],
                "created_at": row["created_at"],
            }

    def count_outbox(self) -> int:
        with self._lock, self._connect() as conn:
            return int(conn.execute("SELECT COUNT(*) FROM gsheet_outbox").fetchone()[0])

    def list_outbox(self) -> list[dict[str, Any]]:
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                "SELECT id, op, payload_json FROM gsheet_outbox ORDER BY id ASC"
            ).fetchall()
            return [
                {"id": r["id"], "op": r["op"], "payload": json.loads(r["payload_json"] or "{}")}
                for r in rows
            ]

    def complete_outbox(self, item_id: int) -> None:
        with self._lock, self._connect() as conn:
            conn.execute("DELETE FROM gsheet_outbox WHERE id = ?", (item_id,))

    def fail_outbox(self, item_id: int, error: str) -> None:
        with self._lock, self._connect() as conn:
            conn.execute(
                "UPDATE gsheet_outbox SET attempts = attempts + 1, last_error = ? WHERE id = ?",
                (str(error)[:500], item_id),
            )

    def clear_outbox(self) -> None:
        with self._lock, self._connect() as conn:
            conn.execute("DELETE FROM gsheet_outbox")

    def shift_outbox_rows_after_delete(self, deleted_row: int, sheet: str = "Sheet1") -> None:
        with self._lock, self._connect() as conn:
            rows = conn.execute("SELECT id, op, payload_json FROM gsheet_outbox ORDER BY id ASC").fetchall()
            for r in rows:
                payload = json.loads(r["payload_json"] or "{}")
                changed = False
                if r["op"] == "delete" and (payload.get("sheet") or "Sheet1") == sheet:
                    rn = payload.get("row_num")
                    if isinstance(rn, int) and rn > deleted_row:
                        payload["row_num"] = rn - 1
                        changed = True
                elif r["op"] == "upsert" and sheet == "Sheet1":
                    rn = payload.get("excel_row")
                    if isinstance(rn, int) and rn > deleted_row:
                        payload["excel_row"] = rn - 1
                        changed = True
                if changed:
                    conn.execute(
                        "UPDATE gsheet_outbox SET payload_json = ? WHERE id = ?",
                        (json.dumps(payload), r["id"]),
                    )

    def remap_outbox_expected_row(self, old_row: int, actual_row: int, j_no: str = "", regn_no: str = "") -> None:
        if old_row == actual_row:
            return
        with self._lock, self._connect() as conn:
            rows = conn.execute("SELECT id, op, payload_json FROM gsheet_outbox ORDER BY id ASC").fetchall()
            for r in rows:
                payload = json.loads(r["payload_json"] or "{}")
                if r["op"] == "delete" and (payload.get("sheet") or "Sheet1") == "Sheet1":
                    if payload.get("row_num") == old_row and (
                        (j_no and payload.get("j_no") == j_no)
                        or (regn_no and str(payload.get("regn_no") or "").upper() == regn_no.upper())
                    ):
                        payload["row_num"] = actual_row
                        conn.execute(
                            "UPDATE gsheet_outbox SET payload_json = ? WHERE id = ?",
                            (json.dumps(payload), r["id"]),
                        )
            conn.execute(
                "UPDATE jobcards SET excel_row = ? WHERE excel_row = ? AND (j_no = ? OR UPPER(regn_no) = UPPER(?))",
                (actual_row, old_row, j_no, regn_no),
            )

    def update_jobcard_excel_row(self, actual_row: int, j_no: str = "", regn_no: str = "") -> None:
        if not actual_row:
            return
        with self._lock, self._connect() as conn:
            if j_no.strip() and regn_no.strip():
                conn.execute(
                    "UPDATE jobcards SET excel_row = ? WHERE excel_row IS NULL AND j_no = ? AND UPPER(regn_no) = UPPER(?)",
                    (actual_row, j_no.strip(), regn_no.strip()),
                )
            elif j_no.strip():
                conn.execute(
                    "UPDATE jobcards SET excel_row = ? WHERE excel_row IS NULL AND j_no = ?",
                    (actual_row, j_no.strip()),
                )

    def get_customer_email(self, mobile: str) -> str:
        if not mobile:
            return ""
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT email FROM customer_emails WHERE mobile = ?", (mobile,)
            ).fetchone()
            return row["email"] if row and row["email"] else ""

    def upsert_customer_email(self, mobile: str, email: str, name: str = "", address: str = "") -> None:
        if not mobile:
            return
        now = dt.datetime.now().isoformat(timespec="seconds")
        with self._lock, self._connect() as conn:
            conn.execute(
                """
                INSERT INTO customer_emails (mobile, email, name, address, updated_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(mobile) DO UPDATE SET
                    email = CASE WHEN excluded.email != '' THEN excluded.email ELSE customer_emails.email END,
                    name = CASE WHEN excluded.name != '' THEN excluded.name ELSE customer_emails.name END,
                    address = CASE WHEN excluded.address != '' THEN excluded.address ELSE customer_emails.address END,
                    updated_at = excluded.updated_at
                """,
                (mobile, email.strip(), name.strip(), address.strip(), now),
            )

    def _row_to_dict(self, row: sqlite3.Row) -> dict[str, Any]:
        d = dict(row)
        d["checklist"] = json.loads(d.pop("checklist_json") or "{}")
        d["services"] = json.loads(d.pop("services_json") or "{}")
        d["internal"] = json.loads(d.pop("internal_json") or "{}")
        return d

    def get_jobcard_by_id(self, card_id: int) -> dict[str, Any] | None:
        with self._lock, self._connect() as conn:
            row = conn.execute("SELECT * FROM jobcards WHERE id = ?", (card_id,)).fetchone()
            return self._row_to_dict(row) if row else None

    def delete_jobcard(self, card_id: int) -> bool:
        with self._lock, self._connect() as conn:
            cur = conn.execute("DELETE FROM jobcards WHERE id = ?", (card_id,))
            return cur.rowcount > 0

    def sync_deleted_excel_row(self, row_num: int, j_no: str = "", regn_no: str = "") -> None:
        with self._lock, self._connect() as conn:
            cur = conn.execute(
                "UPDATE jobcards SET excel_row = NULL, status = 'OPEN', j_no = '' WHERE excel_row = ?",
                (row_num,),
            )
            if cur.rowcount == 0 and j_no.strip():
                if regn_no.strip():
                    conn.execute(
                        "UPDATE jobcards SET excel_row = NULL, status = 'OPEN', j_no = '' "
                        "WHERE j_no = ? AND UPPER(regn_no) = UPPER(?) AND status = 'COMPLETED'",
                        (j_no.strip(), regn_no.strip()),
                    )
                else:
                    conn.execute(
                        "UPDATE jobcards SET excel_row = NULL, status = 'OPEN', j_no = '' "
                        "WHERE j_no = ? AND status = 'COMPLETED'",
                        (j_no.strip(),),
                    )
            conn.execute(
                "UPDATE jobcards SET excel_row = excel_row - 1 WHERE excel_row > ?",
                (row_num,),
            )

    def has_pending_jobcard_jno(self, j_no: str) -> bool:
        """Return True only when an unsynced/OPEN local card holds this J.No."""
        key = str(j_no).strip()
        if not key:
            return False
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM jobcards WHERE j_no = ? AND (status = 'OPEN' OR excel_row IS NULL) LIMIT 1",
                (key,),
            ).fetchone()
            return row is not None

    def get_jobcard_by_jno(self, j_no: str) -> dict[str, Any] | None:
        key = str(j_no).strip()
        if not key:
            return None
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM jobcards WHERE j_no = ? ORDER BY id DESC LIMIT 1", (key,)
            ).fetchone()
            return self._row_to_dict(row) if row else None

    def get_jobcards_by_mobile(self, mobile: str) -> list[dict[str, Any]]:
        if not mobile:
            return []
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM jobcards WHERE mobile = ? ORDER BY id DESC LIMIT 50", (mobile,)
            ).fetchall()
            return [self._row_to_dict(r) for r in rows]

    def list_jobcards(
        self, status: str = "ALL", date_iso: str = "", limit: int = 100
    ) -> list[dict[str, Any]]:
        clauses: list[str] = []
        params: list[Any] = []
        if status and status.upper() != "ALL":
            clauses.append("status = ?")
            params.append(status.upper())
        if date_iso and date_iso.strip():
            clauses.append("date_iso = ?")
            params.append(date_iso.strip())
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        params.append(limit)
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                f"SELECT * FROM jobcards {where} ORDER BY id DESC LIMIT ?",
                params,
            ).fetchall()
            return [self._row_to_dict(r) for r in rows]

    def get_counts(self) -> dict[str, int]:
        today_iso = dt.date.today().isoformat()
        with self._lock, self._connect() as conn:
            open_count = conn.execute(
                "SELECT COUNT(*) FROM jobcards WHERE status = 'OPEN'"
            ).fetchone()[0]
            today_completed = conn.execute(
                "SELECT COUNT(*) FROM jobcards WHERE status = 'COMPLETED' AND date_iso = ?",
                (today_iso,),
            ).fetchone()[0]
            today_total = conn.execute(
                "SELECT COUNT(*) FROM jobcards WHERE date_iso = ?",
                (today_iso,),
            ).fetchone()[0]
            return {
                "open_count": open_count,
                "today_completed": today_completed,
                "today_total": today_total,
            }

    def save_jobcard(self, data: dict[str, Any]) -> dict[str, Any]:
        now = dt.datetime.now().isoformat(timespec="seconds")
        j_no = str(data.get("j_no") or "").strip()
        card_id = data.get("id")

        date_iso = str(data.get("date_iso") or dt.date.today().isoformat()).strip()
        mobile = str(data.get("mobile") or "").strip()
        email = str(data.get("email") or "").strip()
        name = str(data.get("name") or "").strip()
        address = str(data.get("address") or "").strip()

        checklist_json = json.dumps(data.get("checklist") or {})
        services_json = json.dumps(data.get("services") or {})
        internal_json = json.dumps(data.get("internal") or {})
        status = str(data.get("status") or "OPEN").strip().upper()
        excel_row = data.get("excel_row")

        with self._lock, self._connect() as conn:
            existing = None
            if card_id is not None:
                existing = conn.execute(
                    "SELECT id FROM jobcards WHERE id = ?",
                    (int(card_id),),
                ).fetchone()
            elif j_no:
                # Update if an OPEN card (or same date card) exists with same j_no
                existing = conn.execute(
                    "SELECT id FROM jobcards WHERE j_no = ? AND (date_iso = ? OR status = 'OPEN') ORDER BY id DESC LIMIT 1",
                    (j_no, date_iso),
                ).fetchone()

            fields = {
                "j_no": j_no,
                "date_iso": date_iso,
                "time_in": str(data.get("time_in") or "").strip(),
                "time_out": str(data.get("time_out") or "").strip(),
                "name": name,
                "address": address,
                "email": email,
                "mobile": mobile,
                "vehicle_make_model": str(data.get("vehicle_make_model") or "").strip(),
                "company": str(data.get("company") or "").strip(),
                "vehicle": str(data.get("vehicle") or "").strip(),
                "regn_no": str(data.get("regn_no") or "").strip().upper(),
                "odometer_reading": str(data.get("odometer_reading") or "").strip(),
                "avg_kms_day": str(data.get("avg_kms_day") or "").strip(),
                "tyres": str(data.get("tyres") or "").strip(),
                "vehicle_purchase_date": str(data.get("vehicle_purchase_date") or "").strip(),
                "current_tyre_size": str(data.get("current_tyre_size") or "").strip().upper(),
                "current_fitted_brand": str(data.get("current_fitted_brand") or "").strip().upper(),
                "current_fitment_date": str(data.get("current_fitment_date") or "").strip(),
                "odometer_at_fitment": str(data.get("odometer_at_fitment") or "").strip(),
                "kms_covered": str(data.get("kms_covered") or "").strip(),
                "new_fitment_date": str(data.get("new_fitment_date") or "").strip(),
                "new_tyre_size": str(data.get("new_tyre_size") or "").strip().upper(),
                "new_brand_fitted": str(data.get("new_brand_fitted") or "").strip().upper(),
                "fuel_level": str(data.get("fuel_level") or "").strip(),
                "other_observations": str(data.get("other_observations") or "").strip(),
                "checklist_json": checklist_json,
                "services_json": services_json,
                "internal_json": internal_json,
                "status": status,
                "excel_row": excel_row,
                "updated_at": now,
            }

            if existing:
                row_id = existing["id"]
                set_clause = ", ".join(f"{k} = ?" for k in fields)
                conn.execute(
                    f"UPDATE jobcards SET {set_clause} WHERE id = ?",
                    list(fields.values()) + [row_id],
                )
            else:
                fields["created_at"] = now
                cols = ", ".join(fields.keys())
                placeholders = ", ".join("?" for _ in fields)
                cur = conn.execute(
                    f"INSERT INTO jobcards ({cols}) VALUES ({placeholders})",
                    list(fields.values()),
                )
                row_id = cur.lastrowid

            saved = conn.execute("SELECT * FROM jobcards WHERE id = ?", (row_id,)).fetchone()

        if mobile and (email or name or address):
            self.upsert_customer_email(mobile, email, name, address)

        return self._row_to_dict(saved)

    @staticmethod
    def _quotation_row_to_dict(row: sqlite3.Row) -> dict[str, Any]:
        d = dict(row)
        d["items"] = json.loads(d.pop("items_json") or "[]")
        d["terms"] = json.loads(d.pop("terms_json") or "[]")
        return d

    def get_next_quotation_no(self) -> str:
        with self._lock, self._connect() as conn:
            rows = conn.execute("SELECT quotation_no FROM quotations ORDER BY id DESC LIMIT 200").fetchall()
            max_num = 0
            for r in rows:
                qno = str(r["quotation_no"] or "").strip()
                if qno.upper().startswith("Q-"):
                    part = qno[2:].strip()
                    if part.isdigit():
                        max_num = max(max_num, int(part))
                elif qno.isdigit():
                    max_num = max(max_num, int(qno))
            return f"Q-{max_num + 1}"

    def save_quotation(self, data: dict[str, Any]) -> dict[str, Any]:
        now = dt.datetime.now().isoformat(timespec="seconds")
        qid = data.get("id")
        quotation_no = str(data.get("quotation_no") or "").strip() or self.get_next_quotation_no()
        date_iso = str(data.get("date_iso") or dt.date.today().isoformat()).strip()
        items_json = json.dumps(data.get("items") or [])
        terms_json = json.dumps(data.get("terms") or [])
        fields = {
            "quotation_no": quotation_no,
            "date_iso": date_iso,
            "name": str(data.get("name") or "").strip().upper(),
            "vehicle_no": str(data.get("vehicle_no") or "").strip().upper(),
            "care_of": str(data.get("care_of") or "").strip().upper(),
            "gst_pct": float(data.get("gst_pct") if data.get("gst_pct") is not None else 18),
            "items_json": items_json,
            "total_qty": float(data.get("total_qty") or 0),
            "subtotal_amount": float(data.get("subtotal_amount") or 0),
            "sgst_total": float(data.get("sgst_total") or 0),
            "cgst_total": float(data.get("cgst_total") or 0),
            "rounded": float(data.get("rounded") or 0),
            "grand_total": float(data.get("grand_total") or 0),
            "amount_words": str(data.get("amount_words") or "").strip(),
            "terms_json": terms_json,
            "action_type": str(data.get("action_type") or "PRINT").strip().upper(),
            "gsheet_row": data.get("gsheet_row"),
            "updated_at": now,
        }
        with self._lock, self._connect() as conn:
            existing = None
            if qid is not None:
                existing = conn.execute("SELECT id FROM quotations WHERE id = ?", (int(qid),)).fetchone()
            if existing:
                row_id = int(existing["id"])
                set_clause = ", ".join(f"{k} = ?" for k in fields)
                conn.execute(
                    f"UPDATE quotations SET {set_clause} WHERE id = ?",
                    list(fields.values()) + [row_id],
                )
            else:
                fields["created_at"] = now
                cols = ", ".join(fields.keys())
                placeholders = ", ".join("?" for _ in fields)
                cur = conn.execute(
                    f"INSERT INTO quotations ({cols}) VALUES ({placeholders})",
                    list(fields.values()),
                )
                row_id = int(cur.lastrowid)
            saved = conn.execute("SELECT * FROM quotations WHERE id = ?", (row_id,)).fetchone()
        return self._quotation_row_to_dict(saved)

    def list_quotations(self, limit: int = 100) -> list[dict[str, Any]]:
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM quotations ORDER BY id DESC LIMIT ?", (int(limit),)
            ).fetchall()
            return [self._quotation_row_to_dict(r) for r in rows]

    def get_quotation_by_id(self, qid: int) -> dict[str, Any] | None:
        with self._lock, self._connect() as conn:
            row = conn.execute("SELECT * FROM quotations WHERE id = ?", (int(qid),)).fetchone()
            return self._quotation_row_to_dict(row) if row else None

    def update_quotation_gsheet_row(self, quotation_no: str, gsheet_row: int) -> None:
        with self._lock, self._connect() as conn:
            conn.execute(
                "UPDATE quotations SET gsheet_row = ? WHERE quotation_no = ?",
                (int(gsheet_row), str(quotation_no).strip()),
            )

    def list_unsynced_quotations(self) -> list[dict[str, Any]]:
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM quotations WHERE gsheet_row IS NULL ORDER BY id ASC"
            ).fetchall()
            return [self._quotation_row_to_dict(r) for r in rows]

    def delete_quotation(self, qid: int) -> dict[str, Any] | None:
        with self._lock, self._connect() as conn:
            row = conn.execute("SELECT * FROM quotations WHERE id = ?", (int(qid),)).fetchone()
            if not row:
                return None
            item = self._quotation_row_to_dict(row)
            conn.execute("DELETE FROM quotations WHERE id = ?", (int(qid),))
            return item

    def sync_deleted_quotation_row(self, deleted_row: int) -> None:
        row_num = int(deleted_row)
        with self._lock, self._connect() as conn:
            conn.execute(
                "UPDATE quotations SET gsheet_row = NULL WHERE gsheet_row = ?",
                (row_num,),
            )
            conn.execute(
                "UPDATE quotations SET gsheet_row = gsheet_row - 1 WHERE gsheet_row > ?",
                (row_num,),
            )

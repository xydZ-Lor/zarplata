from __future__ import annotations

import hashlib
import os
import sqlite3
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Iterable


@dataclass
class Employee:
    id: int
    last_name: str
    first_name: str
    middle_name: str
    phone: str
    telegram_id: str
    rate_per_day: float
    norm_hours: float
    overtime_rate: float
    trip_rate: float
    status: str


class Database:
    def __init__(self, db_path: str | None = None) -> None:
        if db_path is None:
            base_dir = Path.home() / ".zarplata"
            base_dir.mkdir(parents=True, exist_ok=True)
            db_path = str(base_dir / "zarplata.db")
        self.db_path = db_path
        self._ensure_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _ensure_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT NOT NULL UNIQUE,
                    password_hash TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT
                );

                CREATE TABLE IF NOT EXISTS employees (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    last_name TEXT NOT NULL,
                    first_name TEXT NOT NULL,
                    middle_name TEXT,
                    phone TEXT,
                    telegram_id TEXT,
                    rate_per_day REAL DEFAULT 0,
                    norm_hours REAL DEFAULT 0,
                    overtime_rate REAL DEFAULT 0,
                    trip_rate REAL DEFAULT 0,
                    status TEXT DEFAULT 'active'
                );

                CREATE TABLE IF NOT EXISTS time_entries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    employee_id INTEGER NOT NULL,
                    entry_date TEXT NOT NULL,
                    worked INTEGER DEFAULT 0,
                    overtime_minutes INTEGER DEFAULT 0,
                    trips INTEGER DEFAULT 0,
                    snapshot_rate_per_day REAL,
                    snapshot_overtime_rate REAL,
                    snapshot_trip_rate REAL,
                    UNIQUE(employee_id, entry_date),
                    FOREIGN KEY(employee_id) REFERENCES employees(id)
                );
                """
            )
        self._ensure_default_user()

    def _ensure_default_user(self) -> None:
        if not self.get_user("admin"):
            self.create_user("admin", "admin")

    def _hash_password(self, password: str) -> str:
        return hashlib.sha256(password.encode("utf-8")).hexdigest()

    def get_user(self, username: str) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM users WHERE username = ?", (username,)
            ).fetchone()

    def get_primary_user(self) -> sqlite3.Row | None:
        with self._connect() as conn:
            return conn.execute("SELECT * FROM users ORDER BY id LIMIT 1").fetchone()

    def create_user(self, username: str, password: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO users (username, password_hash) VALUES (?, ?)",
                (username, self._hash_password(password)),
            )

    def verify_user(self, username: str, password: str) -> bool:
        user = self.get_user(username)
        if not user:
            return False
        return user["password_hash"] == self._hash_password(password)

    def update_user_credentials(self, username: str, password: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE users SET username = ?, password_hash = ? WHERE id = 1",
                (username, self._hash_password(password)),
            )

    def get_setting(self, key: str, default: str = "") -> str:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM settings WHERE key = ?", (key,)
            ).fetchone()
        return row["value"] if row else default

    def set_setting(self, key: str, value: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO settings (key, value) VALUES (?, ?)"
                " ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                (key, value),
            )

    def list_employees(self, include_archived: bool = False) -> list[Employee]:
        query = "SELECT * FROM employees"
        params: tuple[str, ...] = ()
        if not include_archived:
            query += " WHERE status = ?"
            params = ("active",)
        query += " ORDER BY last_name, first_name"
        with self._connect() as conn:
            rows = conn.execute(query, params).fetchall()
        return [Employee(**dict(row)) for row in rows]

    def upsert_employee(self, employee: Employee | None, data: dict) -> int:
        with self._connect() as conn:
            if employee is None:
                cursor = conn.execute(
                    """
                    INSERT INTO employees
                    (last_name, first_name, middle_name, phone, telegram_id,
                     rate_per_day, norm_hours, overtime_rate, trip_rate, status)
                    VALUES (:last_name, :first_name, :middle_name, :phone, :telegram_id,
                            :rate_per_day, :norm_hours, :overtime_rate, :trip_rate, :status)
                    """,
                    data,
                )
                return int(cursor.lastrowid)
            conn.execute(
                """
                UPDATE employees SET
                    last_name = :last_name,
                    first_name = :first_name,
                    middle_name = :middle_name,
                    phone = :phone,
                    telegram_id = :telegram_id,
                    rate_per_day = :rate_per_day,
                    norm_hours = :norm_hours,
                    overtime_rate = :overtime_rate,
                    trip_rate = :trip_rate,
                    status = :status
                WHERE id = :id
                """,
                {**data, "id": employee.id},
            )
            return employee.id

    def set_employee_status(self, employee_id: int, status: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE employees SET status = ? WHERE id = ?",
                (status, employee_id),
            )

    def list_time_entries(self, employee_id: int, start: date, end: date) -> list[sqlite3.Row]:
        with self._connect() as conn:
            return conn.execute(
                """
                SELECT * FROM time_entries
                WHERE employee_id = ? AND entry_date BETWEEN ? AND ?
                ORDER BY entry_date
                """,
                (employee_id, start.isoformat(), end.isoformat()),
            ).fetchall()

    def upsert_time_entry(
        self,
        employee_id: int,
        entry_date: date,
        worked: int,
        overtime_minutes: int,
        trips: int,
        snapshot_rate_per_day: float | None,
        snapshot_overtime_rate: float | None,
        snapshot_trip_rate: float | None,
    ) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO time_entries
                (employee_id, entry_date, worked, overtime_minutes, trips,
                 snapshot_rate_per_day, snapshot_overtime_rate, snapshot_trip_rate)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(employee_id, entry_date)
                DO UPDATE SET
                    worked = excluded.worked,
                    overtime_minutes = excluded.overtime_minutes,
                    trips = excluded.trips,
                    snapshot_rate_per_day = COALESCE(time_entries.snapshot_rate_per_day, excluded.snapshot_rate_per_day),
                    snapshot_overtime_rate = COALESCE(time_entries.snapshot_overtime_rate, excluded.snapshot_overtime_rate),
                    snapshot_trip_rate = COALESCE(time_entries.snapshot_trip_rate, excluded.snapshot_trip_rate)
                """,
                (
                    employee_id,
                    entry_date.isoformat(),
                    worked,
                    overtime_minutes,
                    trips,
                    snapshot_rate_per_day,
                    snapshot_overtime_rate,
                    snapshot_trip_rate,
                ),
            )

    def delete_time_entry(self, employee_id: int, entry_date: date) -> None:
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM time_entries WHERE employee_id = ? AND entry_date = ?",
                (employee_id, entry_date.isoformat()),
            )

    def delete_time_entries_for_month(self, year: int, month: int) -> None:
        start = date(year, month, 1).isoformat()
        if month == 12:
            end = date(year + 1, 1, 1).isoformat()
        else:
            end = date(year, month + 1, 1).isoformat()
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM time_entries WHERE entry_date >= ? AND entry_date < ?",
                (start, end),
            )

    def update_snapshots_for_month(self, year: int, month: int) -> None:
        start = date(year, month, 1).isoformat()
        if month == 12:
            end = date(year + 1, 1, 1).isoformat()
        else:
            end = date(year, month + 1, 1).isoformat()
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE time_entries
                SET
                    snapshot_rate_per_day = COALESCE(snapshot_rate_per_day, (
                        SELECT rate_per_day FROM employees WHERE employees.id = time_entries.employee_id
                    )),
                    snapshot_overtime_rate = COALESCE(snapshot_overtime_rate, (
                        SELECT overtime_rate FROM employees WHERE employees.id = time_entries.employee_id
                    )),
                    snapshot_trip_rate = COALESCE(snapshot_trip_rate, (
                        SELECT trip_rate FROM employees WHERE employees.id = time_entries.employee_id
                    ))
                WHERE time_entries.employee_id IN (SELECT id FROM employees)
                  AND entry_date >= ? AND entry_date < ?
                  AND (snapshot_rate_per_day IS NULL
                       OR snapshot_overtime_rate IS NULL
                       OR snapshot_trip_rate IS NULL)
                """,
                (start, end),
            )

    def list_time_entries_for_month(self, year: int, month: int) -> list[sqlite3.Row]:
        start = date(year, month, 1).isoformat()
        if month == 12:
            end = date(year + 1, 1, 1).isoformat()
        else:
            end = date(year, month + 1, 1).isoformat()
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM time_entries WHERE entry_date >= ? AND entry_date < ?",
                (start, end),
            ).fetchall()


def parse_overtime(value: str) -> int:
    value = value.strip()
    if not value:
        return 0
    parts = value.split()
    hours = int(parts[0])
    minutes = int(parts[1]) if len(parts) > 1 else 0
    return hours * 60 + minutes


def format_overtime(minutes: int) -> str:
    if minutes <= 0:
        return ""
    hours, mins = divmod(minutes, 60)
    if mins:
        return f"{hours} {mins}"
    return str(hours)


def calculate_entry_amount(entry: sqlite3.Row, norm_hours: float) -> tuple[float, float, int, float]:
    worked_amount = 0.0
    overtime_amount = 0.0
    trips_amount = 0.0
    total_hours = 0.0
    if entry["worked"]:
        rate = entry["snapshot_rate_per_day"] or 0
        worked_amount += rate
        total_hours += norm_hours
    overtime_minutes = entry["overtime_minutes"] or 0
    overtime_rate = entry["snapshot_overtime_rate"] or 0
    overtime_amount += (overtime_minutes / 60) * overtime_rate
    total_hours += overtime_minutes / 60
    trips = entry["trips"] or 0
    trip_rate = entry["snapshot_trip_rate"] or 0
    trips_amount += trips * trip_rate
    return worked_amount + overtime_amount + trips_amount, worked_amount, trips, total_hours


def ensure_dirs(path: str) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)

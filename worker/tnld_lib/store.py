"""SQLite ledger for TNLD automation rows and processing batches."""

from __future__ import annotations

import csv
import json
import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
import uuid


ROW_COLUMNS = (
    "id",
    "batch_id",
    "period",
    "run_at",
    "source_workbook",
    "source_sheet",
    "source_row",
    "source_fingerprint",
    "truck",
    "refinery",
    "delivery_no",
    "invoice_no",
    "product",
    "quantity_l",
    "lrt30_l",
    "temp_orig",
    "den_orig",
    "loaded_date",
    "received_date",
    "temp_recv",
    "den_recv",
    "remark",
    "po",
    "im4",
    "date_s",
    "status",
    "flags_json",
    "summary_row",
    "operation_row",
    "transit_row",
)
BATCH_COLUMNS = (
    "batch_id",
    "period",
    "trigger",
    "started_at",
    "finished_at",
    "status",
    "rows_in",
    "rows_added",
    "backup_paths",
    "verify_ok",
    "message",
)
VALID_STATUSES = {"pending", "written", "verified", "flagged", "failed"}
ROW_INPUT_COLUMNS = set(ROW_COLUMNS) - {
    "id",
    "batch_id",
    "period",
    "run_at",
    "status",
    "flags_json",
    "summary_row",
    "operation_row",
    "transit_row",
}
LINEAGE_COLUMNS = {"summary_row", "operation_row", "transit_row"}
TEXT_DEFAULTS = {
    "source_workbook": "",
    "truck": "",
    "refinery": "",
    "delivery_no": "",
    "invoice_no": "",
    "product": "",
    "remark": "",
    "po": "",
    "im4": "",
}


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


class Store:
    """SQLite-backed batch and row ledger using only the standard library."""

    def __init__(self, db_path: str):
        self.db_path = str(db_path)
        if self.db_path != ":memory:":
            Path(self.db_path).expanduser().parent.mkdir(parents=True, exist_ok=True)
        self._connection = sqlite3.connect(self.db_path)
        self._connection.row_factory = sqlite3.Row
        self._connection.execute("PRAGMA foreign_keys = ON")
        self._connection.execute("PRAGMA busy_timeout = 5000")
        self._connection.execute("PRAGMA journal_mode = WAL")

    def close(self) -> None:
        self._connection.close()

    def __enter__(self) -> "Store":
        return self

    def __exit__(self, exc_type: Any, exc: Any, traceback: Any) -> None:
        self.close()

    def init_schema(self) -> None:
        """Execute the adjacent idempotent schema.sql file."""
        schema_path = Path(__file__).with_name("schema.sql")
        schema = schema_path.read_text(encoding="utf-8")
        self._connection.executescript(schema)
        self._connection.commit()

    def known_fingerprints(self, period: str) -> set[str]:
        rows = self._connection.execute(
            "SELECT source_fingerprint FROM daily_rows WHERE period = ?",
            (period,),
        )
        return {row[0] for row in rows}

    def begin_batch(self, trigger: str, period: str) -> str:
        now = datetime.now(timezone.utc)
        batch_id = f"{now:%Y%m%d-%H%M%S}-{uuid.uuid4().hex[:4]}"
        self._connection.execute(
            """INSERT INTO batches
               (batch_id, period, trigger, started_at, status)
               VALUES (?, ?, ?, ?, ?)""",
            (batch_id, period, trigger, now.isoformat(timespec="seconds"), "running"),
        )
        self._connection.commit()
        return batch_id

    def finish_batch(
        self,
        batch_id: str,
        status: str,
        rows_in: int,
        rows_added: int,
        backup_paths: list[str],
        verify_ok: bool,
        message: str,
    ) -> None:
        cursor = self._connection.execute(
            """UPDATE batches
               SET finished_at = ?, status = ?, rows_in = ?, rows_added = ?,
                   backup_paths = ?, verify_ok = ?, message = ?
               WHERE batch_id = ?""",
            (
                _now(),
                status,
                int(rows_in),
                int(rows_added),
                json.dumps(list(backup_paths), ensure_ascii=False),
                int(bool(verify_ok)),
                message,
                batch_id,
            ),
        )
        if cursor.rowcount != 1:
            raise KeyError(f"Unknown batch_id: {batch_id}")
        self._connection.commit()

    def put_rows(
        self,
        batch_id: str,
        period: str,
        rows: list[dict],
        status: str | None = None,
    ) -> list[dict]:
        """Insert or update rows by fingerprint without resetting review state."""
        enriched: list[dict] = []
        columns = sorted(ROW_INPUT_COLUMNS)
        insert_columns = [
            "batch_id",
            "period",
            "run_at",
            *columns,
            "status",
            "flags_json",
        ]
        placeholders = ", ".join("?" for _ in insert_columns)

        try:
            with self._connection:
                for row in rows:
                    fingerprint = row.get("source_fingerprint")
                    if not isinstance(fingerprint, str) or not fingerprint.strip():
                        raise ValueError("Each row requires a non-empty source_fingerprint")
                    values_by_column = {}
                    for column in columns:
                        value = row.get(column)
                        if value is None and column in TEXT_DEFAULTS:
                            value = TEXT_DEFAULTS[column]
                        values_by_column[column] = value
                    row_status_explicit = status is not None or "status" in row
                    row_status = status if status is not None else row.get("status", "pending")
                    if row_status is None:
                        row_status = "pending"
                    self._validate_status(row_status)
                    flags_explicit = "flags_json" in row or "flags" in row
                    if "flags_json" in row:
                        flags_value = row["flags_json"]
                    elif "flags" in row:
                        flags_value = row["flags"]
                    else:
                        flags_value = "[]"
                    if flags_value is None:
                        flags_value = "[]"
                    elif not isinstance(flags_value, str):
                        flags_value = json.dumps(flags_value, ensure_ascii=False)

                    update_columns = list(columns)
                    if row_status_explicit:
                        update_columns.append("status")
                    if flags_explicit:
                        update_columns.append("flags_json")
                    update_sql = ", ".join(
                        f"{column} = excluded.{column}" for column in update_columns
                    )
                    sql = (
                        f"INSERT INTO daily_rows ({', '.join(insert_columns)}) "
                        f"VALUES ({placeholders}) "
                        f"ON CONFLICT(source_fingerprint) DO UPDATE SET {update_sql} "
                        "RETURNING id"
                    )
                    values = [
                        batch_id,
                        period,
                        _now(),
                        *(values_by_column[column] for column in columns),
                        row_status,
                        flags_value,
                    ]
                    result = self._connection.execute(sql, values).fetchone()
                    enriched.append({**row, "id": int(result[0]), "batch_id": batch_id, "period": period})
        except sqlite3.IntegrityError as exc:
            if "FOREIGN KEY" in str(exc).upper():
                raise ValueError(f"Unknown batch_id: {batch_id}") from exc
            raise
        return enriched

    def set_status(
        self,
        fingerprint: str,
        status: str,
        flags_json: str | None = None,
        **lineage: int | None,
    ) -> None:
        self._validate_status(status)
        unknown = set(lineage) - LINEAGE_COLUMNS
        if unknown:
            raise ValueError(f"Unsupported lineage field(s): {', '.join(sorted(unknown))}")
        assignments = ["status = ?"]
        values: list[Any] = [status]
        if flags_json is not None:
            assignments.append("flags_json = ?")
            values.append(flags_json)
        for column, value in lineage.items():
            assignments.append(f"{column} = ?")
            values.append(value)
        values.append(fingerprint)
        cursor = self._connection.execute(
            f"UPDATE daily_rows SET {', '.join(assignments)} WHERE source_fingerprint = ?",
            values,
        )
        if cursor.rowcount != 1:
            raise KeyError(f"Unknown source_fingerprint: {fingerprint}")
        self._connection.commit()

    def get_rows(self, period: str | None = None, status: str | None = None) -> list[dict]:
        clauses: list[str] = []
        values: list[str] = []
        if period is not None:
            clauses.append("period = ?")
            values.append(period)
        if status is not None:
            clauses.append("status = ?")
            values.append(status)
        where = f" WHERE {' AND '.join(clauses)}" if clauses else ""
        rows = self._connection.execute(
            "SELECT " + ", ".join(ROW_COLUMNS) + " FROM daily_rows" + where
            + " ORDER BY period, received_date, source_sheet, source_row, id",
            values,
        )
        return [dict(row) for row in rows]

    def get_batch(self, batch_id: str) -> dict | None:
        row = self._connection.execute(
            "SELECT " + ", ".join(BATCH_COLUMNS) + " FROM batches WHERE batch_id = ?",
            (batch_id,),
        ).fetchone()
        if row is None:
            return None
        result = dict(row)
        result["backup_paths"] = json.loads(result["backup_paths"])
        if result["verify_ok"] is not None:
            result["verify_ok"] = bool(result["verify_ok"])
        return result

    def export_csv(self, csv_path: str, period: str | None = None) -> int:
        """Export rows in stable schema order as UTF-8 CSV and return row count."""
        destination = Path(csv_path).expanduser()
        destination.parent.mkdir(parents=True, exist_ok=True)
        rows = self.get_rows(period=period)
        with destination.open("w", encoding="utf-8", newline="") as stream:
            writer = csv.DictWriter(
                stream,
                fieldnames=ROW_COLUMNS,
                extrasaction="ignore",
                lineterminator="\n",
            )
            writer.writeheader()
            writer.writerows(rows)
        return len(rows)

    @staticmethod
    def _validate_status(status: str) -> None:
        if status not in VALID_STATUSES:
            raise ValueError(f"Invalid row status {status!r}; expected one of {sorted(VALID_STATUSES)}")

from __future__ import annotations

import csv
import json
from pathlib import Path
import tempfile
import unittest

from worker.tnld_lib.store import ROW_COLUMNS, Store


class StoreTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp.name) / "ledger.sqlite"
        self.store = Store(str(self.db_path))
        self.store.init_schema()
        self.batch_id = self.store.begin_batch("cli", "2027-01")

    def tearDown(self) -> None:
        self.store.close()
        self.temp.cleanup()

    @staticmethod
    def sample_row(fingerprint: str = "fp-test-0001") -> dict:
        return {
            "source_workbook": "synthetic.xlsx",
            "source_sheet": "TNLD 01.01.2027 TEST",
            "source_row": 6,
            "source_fingerprint": fingerprint,
            "truck": "TEST-0001",
            "refinery": "Thai Oil",
            "delivery_no": "DEL-TEST-01",
            "invoice_no": "TEST0000001",
            "product": "Gasoil",
            "quantity_l": 123.5,
            "lrt30_l": 123.4,
            "temp_orig": 30.0,
            "den_orig": 0.82,
            "loaded_date": "2026-12-31",
            "received_date": "2027-01-01",
            "temp_recv": 31.0,
            "den_recv": 0.821,
            "remark": "ທົດສອບ",
            "po": "PO-TEST",
            "im4": "IM4-TEST",
            "date_s": "2027-01-01",
        }

    def test_schema_initialization_is_idempotent(self) -> None:
        self.store.init_schema()
        self.store.init_schema()
        tables = {
            row[0]
            for row in self.store._connection.execute(
                "SELECT name FROM sqlite_master WHERE type = ?", ("table",)
            )
        }
        self.assertTrue({"batches", "daily_rows"}.issubset(tables))

    def test_insert_and_update_by_fingerprint_is_idempotent(self) -> None:
        first = self.store.put_rows(self.batch_id, "2027-01", [self.sample_row()])[0]
        updated = self.sample_row()
        updated["remark"] = "updated synthetic remark"
        second = self.store.put_rows(self.batch_id, "2027-01", [updated])[0]
        self.assertEqual(first["id"], second["id"])
        rows = self.store.get_rows(period="2027-01")
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["remark"], "updated synthetic remark")
        self.assertEqual(self.store.known_fingerprints("2027-01"), {"fp-test-0001"})

    def test_bare_txrow_without_source_workbook_uses_empty_default(self) -> None:
        row = self.sample_row()
        row.pop("source_workbook")
        inserted = self.store.put_rows(self.batch_id, "2027-01", [row])[0]
        stored = self.store.get_rows(period="2027-01")[0]
        self.assertEqual(inserted["truck"], "TEST-0001")
        self.assertEqual(stored["source_workbook"], "")

    def test_none_flags_json_is_stored_as_empty_json_array(self) -> None:
        row = self.sample_row()
        row["flags_json"] = None
        self.store.put_rows(self.batch_id, "2027-01", [row])
        stored = self.store.get_rows(period="2027-01")[0]
        self.assertEqual(stored["flags_json"], "[]")

    def test_conflict_preserves_review_state_flags_and_lineage(self) -> None:
        flags = [{"code": "SYNTHETIC_REVIEW", "field": "remark"}]
        row = self.sample_row()
        row["flags"] = flags
        self.store.put_rows(self.batch_id, "2027-01", [row])
        stored = self.store.get_rows(period="2027-01")[0]
        self.assertEqual(json.loads(stored["flags_json"]), flags)

        self.store.set_status(
            "fp-test-0001",
            "verified",
            flags_json=json.dumps(flags, ensure_ascii=False),
            summary_row=22,
            operation_row=23,
            transit_row=24,
        )
        update = self.sample_row()
        update["remark"] = "refreshed synthetic remark"
        self.store.put_rows(self.batch_id, "2027-01", [update])
        after_conflict = self.store.get_rows(period="2027-01")[0]
        self.assertEqual(after_conflict["status"], "verified")
        self.assertEqual(json.loads(after_conflict["flags_json"]), flags)
        self.assertEqual(
            (after_conflict["summary_row"], after_conflict["operation_row"], after_conflict["transit_row"]),
            (22, 23, 24),
        )
        self.assertEqual(after_conflict["remark"], "refreshed synthetic remark")

        self.store.set_status("fp-test-0001", "verified", summary_row=25)
        self.assertEqual(self.store.get_rows(period="2027-01")[0]["summary_row"], 25)

    def test_status_and_row_lineage_are_persisted(self) -> None:
        self.store.put_rows(self.batch_id, "2027-01", [self.sample_row()])
        self.store.set_status(
            "fp-test-0001",
            "verified",
            flags_json=json.dumps([], ensure_ascii=False),
            summary_row=12,
            operation_row=13,
            transit_row=14,
        )
        row = self.store.get_rows(status="verified")[0]
        self.assertEqual((row["summary_row"], row["operation_row"], row["transit_row"]), (12, 13, 14))
        self.assertEqual(json.loads(row["flags_json"]), [])

    def test_batch_lifecycle_persists_counts_paths_and_verify(self) -> None:
        started = self.store.get_batch(self.batch_id)
        self.assertEqual(started["status"], "running")
        self.assertIsNone(started["finished_at"])
        self.store.finish_batch(
            self.batch_id,
            "completed",
            rows_in=2,
            rows_added=1,
            backup_paths=["C:/TNLD-Automation/placeholder/backups/before.xlsx"],
            verify_ok=True,
            message="synthetic batch complete",
        )
        finished = self.store.get_batch(self.batch_id)
        self.assertEqual(finished["rows_in"], 2)
        self.assertEqual(finished["rows_added"], 1)
        self.assertTrue(finished["verify_ok"])
        self.assertEqual(len(finished["finished_at"]), 25)
        self.assertEqual(finished["backup_paths"], ["C:/TNLD-Automation/placeholder/backups/before.xlsx"])

    def test_csv_export_count_header_order_and_utf8_encoding(self) -> None:
        self.store.put_rows(self.batch_id, "2027-01", [self.sample_row(), self.sample_row("fp-test-0002")])
        csv_path = Path(self.temp.name) / "out" / "register.csv"
        count = self.store.export_csv(str(csv_path), period="2027-01")
        self.assertEqual(count, 2)
        raw = csv_path.read_bytes()
        self.assertIn("ທົດສອບ".encode("utf-8"), raw)
        with csv_path.open(encoding="utf-8", newline="") as stream:
            reader = csv.DictReader(stream)
            self.assertEqual(tuple(reader.fieldnames), ROW_COLUMNS)
            self.assertEqual(len(list(reader)), 2)


if __name__ == "__main__":
    unittest.main()

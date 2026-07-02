import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path

from webapp.app.db import Database
from webapp.app.normalization import normalize_unit_name


class DatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db = Database(Path(self.temp.name) / "app.db")
        self.db.initialize()

    def tearDown(self):
        self.temp.cleanup()

    def test_normalization_and_alias_lookup(self):
        self.assertEqual(normalize_unit_name("Ủy Ban Nhân Dân  Phường Xóm Chiếu"), "ubnd phường xóm chiếu")
        self.db.upsert_address(
            "UBND Phường Xóm Chiếu", "18 Đoàn Như Hài",
            aliases=["UBND Xóm Chiếu"],
        )
        found = self.db.find_address("ubnd xóm chiếu")
        self.assertEqual(found["address"], "18 Đoàn Như Hài")

    def test_missing_address_blocks_then_refresh_unlocks_job(self):
        now = datetime.now(timezone.utc)
        self.db.create_job("job", "fix.xlsx", "/tmp/fix.xlsx", now.isoformat(),
                           (now + timedelta(hours=24)).isoformat())
        self.db.set_job_analysis("job", [{
            "sourceRow": 3, "name": "UBND Test", "preTax": 100,
            "vat": 8, "afterTax": 108,
        }])
        job, _ = self.db.get_job("job")
        self.assertEqual(job["status"], "missing_addresses")
        self.db.upsert_address("UBND Test", "Số 1 Đường A")
        self.assertEqual(self.db.refresh_job_addresses("job"), "ready")

    def test_template_sets_are_unique_by_normalized_name(self):
        first = self.db.create_template_set("Bộ Mới", "/templates/one")
        self.assertEqual(self.db.get_template_set(first)["display_name"], "Bộ Mới")
        with self.assertRaises(sqlite3.IntegrityError):
            self.db.create_template_set("  bộ mới  ", "/templates/two")

    def test_overwrite_template_set_preserves_id_and_updates_path(self):
        set_id = self.db.create_template_set("Bộ A", "/templates/old")
        self.db.update_template_set(set_id, "Bộ A", "/templates/new")
        record = self.db.get_template_set(set_id)
        self.assertEqual(record["id"], set_id)
        self.assertEqual(record["storage_path"], "/templates/new")

    def test_job_records_resolved_template_snapshot(self):
        now = datetime.now(timezone.utc)
        self.db.create_job(
            "job", "fix.xlsx", "/tmp/fix.xlsx", now.isoformat(),
            (now + timedelta(hours=24)).isoformat(),
            template_name="Bộ A", template_snapshot_path="/tmp/job/templates",
        )
        job, _ = self.db.get_job("job")
        self.assertEqual(job["template_name"], "Bộ A")
        self.assertEqual(job["template_snapshot_path"], "/tmp/job/templates")


if __name__ == "__main__":
    unittest.main()

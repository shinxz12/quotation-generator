import json
import re
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path

from .normalization import normalize_unit_name

SCHEMA = """
PRAGMA foreign_keys=ON;
CREATE TABLE IF NOT EXISTS addresses (
  id INTEGER PRIMARY KEY,
  canonical_name TEXT NOT NULL,
  normalized_name TEXT NOT NULL UNIQUE,
  address TEXT NOT NULL,
  source_type TEXT NOT NULL DEFAULT 'manual',
  source_url TEXT,
  verification_status TEXT NOT NULL DEFAULT 'verified',
  active INTEGER NOT NULL DEFAULT 1,
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS address_aliases (
  id INTEGER PRIMARY KEY,
  address_id INTEGER NOT NULL REFERENCES addresses(id) ON DELETE CASCADE,
  alias TEXT NOT NULL,
  normalized_alias TEXT NOT NULL UNIQUE,
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS jobs (
  id TEXT PRIMARY KEY,
  status TEXT NOT NULL,
  original_filename TEXT NOT NULL,
  upload_path TEXT NOT NULL,
  template_name TEXT NOT NULL DEFAULT 'Template mặc định',
  template_snapshot_path TEXT,
  output_path TEXT,
  unit_count INTEGER NOT NULL DEFAULT 0,
  error_message TEXT,
  created_at TEXT NOT NULL,
  expires_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS job_units (
  id INTEGER PRIMARY KEY,
  job_id TEXT NOT NULL REFERENCES jobs(id) ON DELETE CASCADE,
  source_row INTEGER NOT NULL,
  unit_name TEXT NOT NULL,
  normalized_name TEXT NOT NULL,
  address_id INTEGER REFERENCES addresses(id),
  address_snapshot TEXT,
  pre_tax INTEGER NOT NULL,
  vat INTEGER NOT NULL,
  after_tax INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_job_units_job ON job_units(job_id);
CREATE TABLE IF NOT EXISTS template_sets (
  id TEXT PRIMARY KEY,
  display_name TEXT NOT NULL,
  normalized_name TEXT NOT NULL UNIQUE,
  storage_path TEXT NOT NULL,
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL
);
"""


def now_iso():
    return datetime.now(timezone.utc).isoformat()


def normalize_template_name(value):
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


class Database:
    def __init__(self, path):
        self.path = str(path)

    @contextmanager
    def connect(self):
        Path(self.path).parent.mkdir(parents=True, exist_ok=True)
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys=ON")
        try:
            yield connection
            connection.commit()
        finally:
            connection.close()

    def initialize(self):
        with self.connect() as connection:
            connection.executescript(SCHEMA)
            columns = {
                row["name"] for row in connection.execute("PRAGMA table_info(jobs)")
            }
            if "template_name" not in columns:
                connection.execute(
                    "ALTER TABLE jobs ADD COLUMN template_name TEXT "
                    "NOT NULL DEFAULT 'Template mặc định'"
                )
            if "template_snapshot_path" not in columns:
                connection.execute(
                    "ALTER TABLE jobs ADD COLUMN template_snapshot_path TEXT"
                )

    def upsert_address(self, name, address, source_type="manual", source_url=None,
                       verification_status="verified", aliases=()):
        normalized = normalize_unit_name(name)
        timestamp = now_iso()
        with self.connect() as connection:
            connection.execute(
                """INSERT INTO addresses
                   (canonical_name, normalized_name, address, source_type, source_url,
                    verification_status, created_at, updated_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                   ON CONFLICT(normalized_name) DO UPDATE SET
                     canonical_name=excluded.canonical_name,
                     address=excluded.address,
                     source_type=excluded.source_type,
                     source_url=excluded.source_url,
                     verification_status=excluded.verification_status,
                     active=1,
                     updated_at=excluded.updated_at""",
                (name, normalized, address, source_type, source_url,
                 verification_status, timestamp, timestamp),
            )
            row = connection.execute(
                "SELECT id FROM addresses WHERE normalized_name=?", (normalized,)
            ).fetchone()
            for alias in {name, *aliases}:
                connection.execute(
                    """INSERT INTO address_aliases(address_id, alias, normalized_alias, created_at)
                       VALUES (?, ?, ?, ?)
                       ON CONFLICT(normalized_alias) DO UPDATE SET
                         address_id=excluded.address_id, alias=excluded.alias""",
                    (row["id"], alias, normalize_unit_name(alias), timestamp),
                )
            return row["id"]

    def find_address(self, name):
        normalized = normalize_unit_name(name)
        with self.connect() as connection:
            return connection.execute(
                """SELECT a.* FROM addresses a
                   LEFT JOIN address_aliases x ON x.address_id=a.id
                   WHERE a.active=1 AND
                     (a.normalized_name=? OR x.normalized_alias=?)
                   LIMIT 1""",
                (normalized, normalized),
            ).fetchone()

    def list_addresses(self, query=""):
        needle = f"%{normalize_unit_name(query)}%"
        with self.connect() as connection:
            return connection.execute(
                """SELECT * FROM addresses
                   WHERE active=1 AND normalized_name LIKE ?
                   ORDER BY canonical_name""",
                (needle,),
            ).fetchall()

    def create_job(
        self, job_id, original_filename, upload_path, created_at, expires_at,
        template_name="Template mặc định", template_snapshot_path=None,
    ):
        with self.connect() as connection:
            connection.execute(
                """INSERT INTO jobs(
                     id,status,original_filename,upload_path,template_name,
                     template_snapshot_path,created_at,expires_at
                   ) VALUES (?, 'uploaded', ?, ?, ?, ?, ?, ?)""",
                (
                    job_id, original_filename, upload_path, template_name,
                    template_snapshot_path, created_at, expires_at,
                ),
            )

    def create_template_set(self, display_name, storage_path, set_id=None):
        timestamp = now_iso()
        set_id = set_id or str(uuid.uuid4())
        with self.connect() as connection:
            connection.execute(
                """INSERT INTO template_sets(
                     id,display_name,normalized_name,storage_path,created_at,updated_at
                   ) VALUES (?,?,?,?,?,?)""",
                (
                    set_id, display_name.strip(), normalize_template_name(display_name),
                    str(storage_path), timestamp, timestamp,
                ),
            )
        return set_id

    def get_template_set(self, set_id):
        with self.connect() as connection:
            return connection.execute(
                "SELECT * FROM template_sets WHERE id=?", (set_id,)
            ).fetchone()

    def find_template_set_by_name(self, display_name):
        with self.connect() as connection:
            return connection.execute(
                "SELECT * FROM template_sets WHERE normalized_name=?",
                (normalize_template_name(display_name),),
            ).fetchone()

    def list_template_sets(self):
        with self.connect() as connection:
            return connection.execute(
                "SELECT * FROM template_sets ORDER BY display_name COLLATE NOCASE"
            ).fetchall()

    def update_template_set(self, set_id, display_name, storage_path):
        with self.connect() as connection:
            connection.execute(
                """UPDATE template_sets
                   SET display_name=?,normalized_name=?,storage_path=?,updated_at=?
                   WHERE id=?""",
                (
                    display_name.strip(), normalize_template_name(display_name),
                    str(storage_path), now_iso(), set_id,
                ),
            )
        return set_id

    def set_job_analysis(self, job_id, units):
        with self.connect() as connection:
            connection.execute("DELETE FROM job_units WHERE job_id=?", (job_id,))
            missing = False
            for unit in units:
                address = self._find_address(connection, unit["name"])
                missing = missing or address is None
                connection.execute(
                    """INSERT INTO job_units
                       (job_id,source_row,unit_name,normalized_name,address_id,address_snapshot,
                        pre_tax,vat,after_tax)
                       VALUES (?,?,?,?,?,?,?,?,?)""",
                    (job_id, unit["sourceRow"], unit["name"], normalize_unit_name(unit["name"]),
                     address["id"] if address else None, address["address"] if address else None,
                     unit["preTax"], unit["vat"], unit["afterTax"]),
                )
            connection.execute(
                "UPDATE jobs SET status=?, unit_count=? WHERE id=?",
                ("missing_addresses" if missing else "ready", len(units), job_id),
            )

    def _find_address(self, connection, name):
        normalized = normalize_unit_name(name)
        return connection.execute(
            """SELECT a.* FROM addresses a
               LEFT JOIN address_aliases x ON x.address_id=a.id
               WHERE a.active=1 AND (a.normalized_name=? OR x.normalized_alias=?)
               LIMIT 1""",
            (normalized, normalized),
        ).fetchone()

    def refresh_job_addresses(self, job_id):
        with self.connect() as connection:
            units = connection.execute(
                "SELECT id,unit_name FROM job_units WHERE job_id=?", (job_id,)
            ).fetchall()
            missing = False
            for unit in units:
                address = self._find_address(connection, unit["unit_name"])
                missing = missing or address is None
                connection.execute(
                    "UPDATE job_units SET address_id=?,address_snapshot=? WHERE id=?",
                    (address["id"] if address else None,
                     address["address"] if address else None, unit["id"]),
                )
            status = "missing_addresses" if missing else "ready"
            connection.execute("UPDATE jobs SET status=? WHERE id=?", (status, job_id))
            return status

    def get_job(self, job_id):
        with self.connect() as connection:
            job = connection.execute("SELECT * FROM jobs WHERE id=?", (job_id,)).fetchone()
            units = connection.execute(
                "SELECT * FROM job_units WHERE job_id=? ORDER BY source_row", (job_id,)
            ).fetchall()
            return job, units

    def update_job(self, job_id, status, output_path=None, error_message=None):
        with self.connect() as connection:
            connection.execute(
                "UPDATE jobs SET status=?,output_path=?,error_message=? WHERE id=?",
                (status, output_path, error_message, job_id),
            )

    def expired_jobs(self, now):
        with self.connect() as connection:
            return connection.execute(
                "SELECT * FROM jobs WHERE expires_at<=?", (now,)
            ).fetchall()

    def delete_job(self, job_id):
        with self.connect() as connection:
            connection.execute("DELETE FROM jobs WHERE id=?", (job_id,))

    def seed_json(self, path):
        records = json.loads(Path(path).read_text())
        for record in records:
            if self.find_address(record["name"]):
                continue
            self.upsert_address(
                record["name"], record["address"],
                record.get("source_type", "manual"), record.get("source_url"),
                record.get("verification_status", "needs_review"),
                record.get("aliases", []),
            )

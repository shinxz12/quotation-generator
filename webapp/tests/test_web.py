import os
import re
import tempfile
import unittest
import zipfile
from io import BytesIO
from pathlib import Path

from docx import Document
from fastapi.testclient import TestClient
TEMP = tempfile.TemporaryDirectory()
os.environ["DATABASE_PATH"] = str(Path(TEMP.name) / "app.db")
os.environ["WORK_ROOT"] = str(Path(TEMP.name) / "jobs")
os.environ["TEMPLATE_ROOT"] = str(Path(TEMP.name) / "templates")
os.environ["SECURE_COOKIE"] = "0"
os.environ["APP_PASSWORD"] = "Pass@123"

from webapp.app.main import app, database  # noqa: E402


class WebTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.client_context = TestClient(app)
        cls.client = cls.client_context.__enter__()

    @classmethod
    def tearDownClass(cls):
        cls.client_context.__exit__(None, None, None)
        TEMP.cleanup()

    def login(self):
        response = self.client.post("/login", data={"password": "Pass@123"}, follow_redirects=True)
        self.assertEqual(response.status_code, 200)
        return re.search(r'name="csrf" value="([^"]+)"', response.text).group(1)

    def docx_bytes(self, text):
        stream = BytesIO()
        document = Document()
        document.add_paragraph(text)
        document.save(stream)
        return stream.getvalue()

    def create_job(self, csrf, template_set_id=""):
        with Path("generator/fix.xlsx").open("rb") as handle:
            response = self.client.post(
                "/jobs",
                data={"csrf": csrf, "template_set_id": template_set_id},
                files={"file": ("fix.xlsx", handle)},
                follow_redirects=False,
            )
        return response.headers["location"]

    def complete_job(self, csrf):
        job_url = self.create_job(csrf)
        page = self.client.get(job_url)
        page_csrf = re.search(
            r'name="csrf" value="([^"]+)"', page.text
        ).group(1)
        generated = self.client.post(
            f"{job_url}/generate",
            data={"csrf": page_csrf},
            follow_redirects=True,
        )
        self.assertIn("Trạng thái: completed", generated.text)
        return job_url

    def test_password_protects_home(self):
        anonymous = TestClient(app)
        response = anonymous.get("/", follow_redirects=False)
        self.assertEqual(response.status_code, 303)
        self.assertEqual(response.headers["location"], "/login")

    def test_home_lists_template_controls(self):
        self.login()
        response = self.client.get("/")
        self.assertIn("Template mặc định", response.text)
        self.assertIn('name="template_set_id"', response.text)
        self.assertIn('name="quote_template"', response.text)
        self.assertIn('name="contract_template"', response.text)
        self.assertIn('name="acceptance_template"', response.text)

    def test_create_job_snapshots_individual_override(self):
        csrf = self.login()
        with Path("generator/fix.xlsx").open("rb") as handle:
            response = self.client.post(
                "/jobs",
                data={"csrf": csrf, "template_set_id": ""},
                files={
                    "file": (
                        "fix.xlsx", handle,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    ),
                    "contract_template": (
                        "custom.docx", self.docx_bytes("CUSTOM CONTRACT"),
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    ),
                },
                follow_redirects=False,
            )
        job_id = response.headers["location"].rsplit("/", 1)[-1]
        job, _ = database.get_job(job_id)
        snapshot = Path(job["template_snapshot_path"])
        self.assertIn(
            "CUSTOM CONTRACT",
            "\n".join(
                paragraph.text
                for paragraph in Document(snapshot / "contract.docx").paragraphs
            ),
        )
        self.assertTrue((snapshot / "quote.xlsx").is_file())
        self.assertTrue((snapshot / "acceptance.docx").is_file())

    def test_invalid_template_upload_returns_400_without_job(self):
        csrf = self.login()
        before = set(Path(os.environ["WORK_ROOT"]).glob("*"))
        with Path("generator/fix.xlsx").open("rb") as handle:
            response = self.client.post(
                "/jobs",
                data={"csrf": csrf},
                files={
                    "file": ("fix.xlsx", handle),
                    "contract_template": ("broken.docx", b"not-office"),
                },
            )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Hợp đồng", response.text)
        self.assertEqual(set(Path(os.environ["WORK_ROOT"]).glob("*")), before)

    def test_missing_address_blocks_then_manual_address_unlocks(self):
        csrf = self.login()
        with database.connect() as connection:
            connection.execute(
                "UPDATE addresses SET active=0 WHERE normalized_name=?",
                ("ubnd xã bình chánh",),
            )
        with Path("generator/fix.xlsx").open("rb") as handle:
            response = self.client.post(
                "/jobs", data={"csrf": csrf},
                files={"file": ("fix.xlsx", handle, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                follow_redirects=False,
            )
        self.assertEqual(response.status_code, 303)
        job_url = response.headers["location"]
        page = self.client.get(job_url)
        self.assertIn("missing_addresses", page.text)
        csrf = re.search(r'name="csrf" value="([^"]+)"', page.text).group(1)
        saved = self.client.post(
            f"{job_url}/addresses",
            data={"csrf": csrf, "unit_name": "UBND Xã Bình Chánh", "address": "Số 1 Đường Mới"},
            follow_redirects=True,
        )
        self.assertIn("Trạng thái: ready", saved.text)

    def test_ready_job_generates_downloadable_utf8_zip(self):
        csrf = self.login()
        with Path("generator/fix.xlsx").open("rb") as handle:
            response = self.client.post(
                "/jobs", data={"csrf": csrf},
                files={"file": ("fix.xlsx", handle, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                follow_redirects=False,
            )
        job_url = response.headers["location"]
        page = self.client.get(job_url)
        self.assertIn("Trạng thái: ready", page.text)
        csrf = re.search(r'name="csrf" value="([^"]+)"', page.text).group(1)
        generated = self.client.post(
            f"{job_url}/generate", data={"csrf": csrf}, follow_redirects=True
        )
        self.assertIn("Trạng thái: completed", generated.text)
        download = self.client.get(f"{job_url}/download")
        self.assertEqual(download.status_code, 200)
        with zipfile.ZipFile(BytesIO(download.content)) as archive:
            self.assertEqual(len(archive.namelist()), 63)
            self.assertIsNone(archive.testzip())
            self.assertTrue(all(info.flag_bits & 0x800 for info in archive.infolist()))

    def test_completed_job_can_save_and_reuse_template_set(self):
        csrf = self.login()
        job_url = self.complete_job(csrf)
        saved = self.client.post(
            f"{job_url}/templates",
            data={"csrf": csrf, "template_name": "Bộ tháng 7"},
            follow_redirects=True,
        )
        self.assertIn("Đã lưu template “Bộ tháng 7”", saved.text)
        record = database.find_template_set_by_name("bộ tháng 7")
        self.assertIsNotNone(record)

        home = self.client.get("/")
        self.assertIn("Bộ tháng 7", home.text)
        second_url = self.create_job(csrf, template_set_id=record["id"])
        second_job, _ = database.get_job(second_url.rsplit("/", 1)[-1])
        self.assertEqual(second_job["template_name"], "Bộ tháng 7")

    def test_duplicate_template_name_requires_explicit_overwrite(self):
        csrf = self.login()
        job_url = self.complete_job(csrf)
        first = self.client.post(
            f"{job_url}/templates",
            data={"csrf": csrf, "template_name": "Bộ ghi đè"},
            follow_redirects=True,
        )
        self.assertIn("Đã lưu", first.text)
        duplicate = self.client.post(
            f"{job_url}/templates",
            data={"csrf": csrf, "template_name": " bộ ghi đè "},
        )
        self.assertIn("Xác nhận ghi đè", duplicate.text)
        confirmed = self.client.post(
            f"{job_url}/templates",
            data={
                "csrf": csrf,
                "template_name": "Bộ ghi đè",
                "overwrite": "true",
            },
            follow_redirects=True,
        )
        self.assertIn("Đã ghi đè template “Bộ ghi đè”", confirmed.text)

    def test_template_save_requires_completed_job_and_valid_csrf(self):
        csrf = self.login()
        job_url = self.create_job(csrf)
        rejected = self.client.post(
            f"{job_url}/templates",
            data={"csrf": csrf, "template_name": "Chưa xong"},
        )
        self.assertEqual(rejected.status_code, 409)
        bad_csrf = self.client.post(
            f"{job_url}/templates",
            data={"csrf": "wrong", "template_name": "Sai CSRF"},
        )
        self.assertEqual(bad_csrf.status_code, 403)


if __name__ == "__main__":
    unittest.main()

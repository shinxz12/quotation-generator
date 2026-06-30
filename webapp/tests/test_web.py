import os
import re
import tempfile
import unittest
import zipfile
from io import BytesIO
from pathlib import Path

from fastapi.testclient import TestClient
TEMP = tempfile.TemporaryDirectory()
os.environ["DATABASE_PATH"] = str(Path(TEMP.name) / "app.db")
os.environ["WORK_ROOT"] = str(Path(TEMP.name) / "jobs")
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

    def test_password_protects_home(self):
        anonymous = TestClient(app)
        response = anonymous.get("/", follow_redirects=False)
        self.assertEqual(response.status_code, 303)
        self.assertEqual(response.headers["location"], "/login")

    def test_missing_address_blocks_then_manual_address_unlocks(self):
        csrf = self.login()
        with database.connect() as connection:
            connection.execute(
                "UPDATE addresses SET active=0 WHERE normalized_name=?",
                ("ubnd xã bình chánh",),
            )
        with Path("new_format/fix.xlsx").open("rb") as handle:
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
        with Path("new_format/fix.xlsx").open("rb") as handle:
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


if __name__ == "__main__":
    unittest.main()

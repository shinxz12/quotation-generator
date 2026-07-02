import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from docx import Document
from fastapi import UploadFile
from openpyxl import Workbook, load_workbook

from webapp.app.db import Database
from webapp.app.jobs import JobService
from webapp.app.template_sets import TemplateService, TemplateSetExists


def workbook_bytes(text):
    stream = BytesIO()
    book = Workbook()
    book.active["A1"] = text
    book.save(stream)
    book.close()
    return stream.getvalue()


def document_bytes(text):
    stream = BytesIO()
    document = Document()
    document.add_paragraph(text)
    document.save(stream)
    return stream.getvalue()


def upload(filename, content):
    return UploadFile(filename=filename, file=BytesIO(content))


def document_text(path):
    return "\n".join(paragraph.text for paragraph in Document(path).paragraphs)


class TemplateServiceTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.defaults = self.root / "defaults"
        self.defaults.mkdir()
        (self.defaults / "BG_Default.xlsx").write_bytes(workbook_bytes("DEFAULT QUOTE"))
        (self.defaults / "2. Hợp đồng.docx").write_bytes(document_bytes("DEFAULT CONTRACT"))
        (self.defaults / "3. Biên bản.docx").write_bytes(document_bytes("DEFAULT ACCEPTANCE"))
        self.db = Database(self.root / "app.db")
        self.db.initialize()
        self.service = TemplateService(
            self.db, self.root / "saved", self.defaults, max_upload_mb=1
        )
        self.job_root = self.root / "job"
        self.job_root.mkdir()

    def tearDown(self):
        self.temp.cleanup()

    async def test_snapshot_inherits_base_and_overrides_one_role(self):
        snapshot, display_name = await self.service.create_snapshot(
            self.job_root,
            selected_set_id=None,
            uploads={"contract": upload("custom.docx", document_bytes("CUSTOM"))},
        )
        self.assertEqual(display_name, "Template mặc định")
        self.assertEqual(
            load_workbook(snapshot / "quote.xlsx").active["A1"].value,
            "DEFAULT QUOTE",
        )
        self.assertIn("CUSTOM", document_text(snapshot / "contract.docx"))
        self.assertIn(
            "DEFAULT ACCEPTANCE", document_text(snapshot / "acceptance.docx")
        )

    async def test_rejects_invalid_role_file(self):
        with self.assertRaisesRegex(ValueError, "Hợp đồng"):
            await self.service.create_snapshot(
                self.job_root,
                None,
                {"contract": upload("bad.docx", b"not-a-zip")},
            )

    async def test_rejects_wrong_extension_and_unknown_set(self):
        with self.assertRaisesRegex(ValueError, "Báo giá"):
            await self.service.create_snapshot(
                self.job_root,
                None,
                {"quote": upload("bad.docx", workbook_bytes("WRONG"))},
            )
        with self.assertRaisesRegex(ValueError, "không tồn tại"):
            await self.service.create_snapshot(self.job_root, "missing", {})

    async def test_rejects_oversized_upload(self):
        self.service.max_upload_bytes = 10
        with self.assertRaisesRegex(ValueError, "vượt quá"):
            await self.service.create_snapshot(
                self.job_root,
                None,
                {"contract": upload("large.docx", document_bytes("LARGE"))},
            )

    async def test_save_requires_confirmation_before_overwrite(self):
        snapshot, _ = await self.service.create_snapshot(self.job_root, None, {})
        saved = self.service.save_snapshot(snapshot, "Bộ A", overwrite=False)
        with self.assertRaises(TemplateSetExists) as caught:
            self.service.save_snapshot(snapshot, " bộ a ", overwrite=False)
        self.assertEqual(caught.exception.set_id, saved["id"])
        replaced = self.service.save_snapshot(snapshot, "Bộ A", overwrite=True)
        self.assertEqual(replaced["id"], saved["id"])

    async def test_saved_set_is_complete_and_snapshot_is_isolated(self):
        snapshot, _ = await self.service.create_snapshot(
            self.job_root,
            None,
            {"contract": upload("custom.docx", document_bytes("VERSION ONE"))},
        )
        saved = self.service.save_snapshot(snapshot, "Bộ Một", overwrite=False)
        second_job = self.root / "second-job"
        second_job.mkdir()
        second_snapshot, display_name = await self.service.create_snapshot(
            second_job, saved["id"], {}
        )
        self.assertEqual(display_name, "Bộ Một")
        self.assertIn("VERSION ONE", document_text(second_snapshot / "contract.docx"))

        replacement_job = self.root / "replacement-job"
        replacement_job.mkdir()
        replacement, _ = await self.service.create_snapshot(
            replacement_job,
            None,
            {"contract": upload("custom.docx", document_bytes("VERSION TWO"))},
        )
        self.service.save_snapshot(replacement, "Bộ Một", overwrite=True)
        self.assertIn("VERSION ONE", document_text(second_snapshot / "contract.docx"))

    async def test_reserved_or_blank_name_is_rejected(self):
        snapshot, _ = await self.service.create_snapshot(self.job_root, None, {})
        for name in ("", "   ", "template mặc định"):
            with self.subTest(name=name), self.assertRaises(ValueError):
                self.service.save_snapshot(snapshot, name, overwrite=False)


class JobTemplateSnapshotTests(unittest.IsolatedAsyncioTestCase):
    async def test_generate_passes_job_template_snapshot_to_pipeline(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            snapshot = root / "templates"
            snapshot.mkdir()

            class FakeDatabase:
                def get_job(self, job_id):
                    return ({
                        "id": job_id,
                        "status": "ready",
                        "upload_path": str(root / "input.xlsx"),
                        "template_snapshot_path": str(snapshot),
                    }, [{
                        "unit_name": "UBND Test",
                        "address_snapshot": "Số 1 Đường A",
                    }])

                def update_job(self, *args, **kwargs):
                    return None

            service = JobService(
                FakeDatabase(),
                SimpleNamespace(work_root=root, max_upload_mb=1),
            )
            with patch(
                "webapp.app.jobs.generate_job",
                return_value=([], root / "output.zip"),
            ) as generate:
                await service.generate("job")
            self.assertEqual(
                generate.call_args.kwargs["template_root"],
                snapshot,
            )


if __name__ == "__main__":
    unittest.main()

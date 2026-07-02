import asyncio
import json
import shutil
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path

from fastapi import UploadFile

from .pipeline import generate_job, parse_source

GENERATION_LOCK = asyncio.Lock()


class JobService:
    def __init__(self, database, settings, template_service=None):
        self.db = database
        self.settings = settings
        self.template_service = template_service
        self.settings.work_root.mkdir(parents=True, exist_ok=True)

    async def create_from_upload(
        self, upload: UploadFile, template_set_id="", template_uploads=None
    ):
        if not upload.filename or not upload.filename.lower().endswith(".xlsx"):
            raise ValueError("Chỉ chấp nhận file .xlsx")
        content = await upload.read(self.settings.max_upload_mb * 1024 * 1024 + 1)
        if len(content) > self.settings.max_upload_mb * 1024 * 1024:
            raise ValueError(f"File vượt quá {self.settings.max_upload_mb} MB")
        if not content.startswith(b"PK"):
            raise ValueError("File không phải workbook XLSX hợp lệ")
        job_id = str(uuid.uuid4())
        job_root = self.settings.work_root / job_id
        job_root.mkdir(parents=True)
        input_path = job_root / "input.xlsx"
        input_path.write_bytes(content)
        try:
            snapshot_path, template_name = await self.template_service.create_snapshot(
                job_root, template_set_id, template_uploads or {}
            )
        except Exception:
            shutil.rmtree(job_root, ignore_errors=True)
            raise
        now = datetime.now(timezone.utc)
        self.db.create_job(
            job_id, upload.filename, str(input_path), now.isoformat(),
            (now + timedelta(hours=self.settings.retention_hours)).isoformat(),
            template_name=template_name,
            template_snapshot_path=str(snapshot_path),
        )
        try:
            units = await asyncio.to_thread(parse_source, input_path)
            (job_root / "units.json").write_text(json.dumps(units, ensure_ascii=False, indent=2))
            self.db.set_job_analysis(job_id, units)
        except Exception as error:
            self.db.update_job(job_id, "invalid", error_message=str(error))
        return job_id

    async def generate(self, job_id):
        async with GENERATION_LOCK:
            job, units = self.db.get_job(job_id)
            if not job or job["status"] != "ready":
                raise ValueError("Job chưa sẵn sàng")
            addresses = {
                unit["unit_name"]: unit["address_snapshot"]
                for unit in units if unit["address_snapshot"]
            }
            self.db.update_job(job_id, "generating")
            job_root = self.settings.work_root / job_id
            output_root = job_root / "output"
            try:
                _, zip_path = await asyncio.to_thread(
                    generate_job,
                    Path(job["upload_path"]),
                    output_root,
                    addresses,
                    template_root=Path(job["template_snapshot_path"]),
                )
                self.db.update_job(job_id, "completed", output_path=str(zip_path))
            except Exception as error:
                self.db.update_job(job_id, "failed", error_message=str(error))

    def cleanup_expired(self):
        now = datetime.now(timezone.utc).isoformat()
        for job in self.db.expired_jobs(now):
            root = self.settings.work_root / job["id"]
            if root.exists():
                shutil.rmtree(root)
            zip_path = root / "output.zip"
            if zip_path.exists():
                zip_path.unlink()
            self.db.delete_job(job["id"])

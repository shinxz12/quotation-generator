import shutil
import uuid
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from .db import normalize_template_name


DEFAULT_NAME = "Template mặc định"
ROLE_FILES = {
    "quote": ("Báo giá", "quote.xlsx", ".xlsx"),
    "contract": ("Hợp đồng", "contract.docx", ".docx"),
    "acceptance": ("Biên bản nghiệm thu", "acceptance.docx", ".docx"),
}


class TemplateSetExists(ValueError):
    def __init__(self, set_id, display_name):
        self.set_id = set_id
        self.display_name = display_name
        super().__init__(f"Template “{display_name}” đã tồn tại")


class TemplateService:
    def __init__(self, database, storage_root, default_root, max_upload_mb):
        self.db = database
        self.storage_root = Path(storage_root)
        self.default_root = Path(default_root)
        self.max_upload_bytes = max_upload_mb * 1024 * 1024
        self.storage_root.mkdir(parents=True, exist_ok=True)

    def list_options(self):
        return [
            {"id": "", "display_name": DEFAULT_NAME},
            *[dict(record) for record in self.db.list_template_sets()],
        ]

    def _default_files(self):
        candidates = {
            "quote": next(self.default_root.glob("BG_*.xlsx"), None),
            "contract": (
                next(self.default_root.glob("2. Hợp đồng*.docx"), None)
                or next(self.default_root.glob("2. Hợp*.docx"), None)
            ),
            "acceptance": (
                next(self.default_root.glob("3. Biên bản*.docx"), None)
                or next(self.default_root.glob("3. Biên*.docx"), None)
            ),
        }
        missing = [ROLE_FILES[role][0] for role, path in candidates.items() if not path]
        if missing:
            raise ValueError(f"Thiếu template mặc định: {', '.join(missing)}")
        return candidates

    def _base_files(self, selected_set_id):
        if not selected_set_id:
            return self._default_files(), DEFAULT_NAME
        record = self.db.get_template_set(selected_set_id)
        if not record:
            raise ValueError("Template đã chọn không tồn tại")
        root = Path(record["storage_path"])
        return {
            role: root / filename
            for role, (_, filename, _) in ROLE_FILES.items()
        }, record["display_name"]

    def _validate_file(self, role, path, original_name=None):
        label, _, extension = ROLE_FILES[role]
        name = original_name or path.name
        if not name.lower().endswith(extension):
            raise ValueError(f"{label}: chỉ chấp nhận file {extension}")
        if not path.is_file() or path.stat().st_size == 0:
            raise ValueError(f"{label}: file trống hoặc không tồn tại")
        with path.open("rb") as handle:
            if handle.read(2) != b"PK":
                raise ValueError(f"{label}: file Office không hợp lệ")
        try:
            if extension == ".xlsx":
                book = load_workbook(path, read_only=True)
                book.close()
            else:
                Document(path)
        except Exception as error:
            raise ValueError(f"{label}: không thể mở file") from error

    async def _write_upload(self, role, upload, destination):
        label = ROLE_FILES[role][0]
        if not upload.filename:
            return False
        content = await upload.read(self.max_upload_bytes + 1)
        if len(content) > self.max_upload_bytes:
            raise ValueError(
                f"{label}: file vượt quá {self.max_upload_bytes // (1024 * 1024)} MB"
            )
        destination.write_bytes(content)
        self._validate_file(role, destination, upload.filename)
        return True

    async def create_snapshot(self, job_root, selected_set_id, uploads):
        job_root = Path(job_root)
        job_root.mkdir(parents=True, exist_ok=True)
        pending = job_root / "templates.pending"
        snapshot = job_root / "templates"
        shutil.rmtree(pending, ignore_errors=True)
        pending.mkdir()
        try:
            base_files, display_name = self._base_files(selected_set_id)
            for role, source in base_files.items():
                self._validate_file(role, source)
                shutil.copy2(source, pending / ROLE_FILES[role][1])
            for role, upload in uploads.items():
                if role not in ROLE_FILES or upload is None:
                    continue
                await self._write_upload(role, upload, pending / ROLE_FILES[role][1])
            for role, (_, filename, _) in ROLE_FILES.items():
                self._validate_file(role, pending / filename)
            shutil.rmtree(snapshot, ignore_errors=True)
            pending.replace(snapshot)
            return snapshot, display_name
        except Exception:
            shutil.rmtree(pending, ignore_errors=True)
            raise

    def _validate_snapshot(self, snapshot):
        snapshot = Path(snapshot)
        for role, (_, filename, _) in ROLE_FILES.items():
            self._validate_file(role, snapshot / filename)

    def save_snapshot(self, snapshot, display_name, overwrite=False):
        display_name = " ".join(str(display_name or "").split())
        normalized = normalize_template_name(display_name)
        if not normalized:
            raise ValueError("Tên template không được để trống")
        if normalized == normalize_template_name(DEFAULT_NAME):
            raise ValueError("Không thể ghi đè template mặc định")
        self._validate_snapshot(snapshot)

        existing = self.db.find_template_set_by_name(display_name)
        if existing and not overwrite:
            raise TemplateSetExists(existing["id"], existing["display_name"])

        set_id = existing["id"] if existing else str(uuid.uuid4())
        target = self.storage_root / set_id
        pending = self.storage_root / f".{set_id}.{uuid.uuid4().hex}.pending"
        backup = self.storage_root / f".{set_id}.{uuid.uuid4().hex}.backup"
        pending.mkdir(parents=True)
        try:
            for _, (_, filename, _) in ROLE_FILES.items():
                shutil.copy2(Path(snapshot) / filename, pending / filename)
            self._validate_snapshot(pending)
            if target.exists():
                target.replace(backup)
            pending.replace(target)
            try:
                if existing:
                    self.db.update_template_set(set_id, display_name, target)
                else:
                    self.db.create_template_set(display_name, target, set_id=set_id)
            except Exception:
                shutil.rmtree(target, ignore_errors=True)
                if backup.exists():
                    backup.replace(target)
                raise
            shutil.rmtree(backup, ignore_errors=True)
        finally:
            shutil.rmtree(pending, ignore_errors=True)
        return dict(self.db.get_template_set(set_id))

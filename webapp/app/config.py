import os
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class Settings:
    app_password: str = os.getenv("APP_PASSWORD", "Pass@123")
    secret_key: str = os.getenv("SECRET_KEY", "change-me-in-production")
    database_path: Path = Path(os.getenv("DATABASE_PATH", "./.data/app.db"))
    work_root: Path = Path(os.getenv("WORK_ROOT", "./.work/jobs"))
    template_root: Path = Path(os.getenv("TEMPLATE_ROOT", "./.data/templates"))
    retention_hours: int = int(os.getenv("RETENTION_HOURS", "24"))
    max_upload_mb: int = int(os.getenv("MAX_UPLOAD_MB", "20"))
    secure_cookie: bool = os.getenv("SECURE_COOKIE", "0") == "1"

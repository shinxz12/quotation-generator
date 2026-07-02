import asyncio
from contextlib import asynccontextmanager, suppress
from pathlib import Path
from typing import Optional
from urllib.parse import quote

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.middleware.sessions import SessionMiddleware

from .auth import csrf_token, require_login, verify_csrf, verify_password
from .config import Settings
from .db import Database
from .jobs import JobService
from .template_sets import TemplateService, TemplateSetExists

BASE = Path(__file__).resolve().parents[1]
settings = Settings()
database = Database(settings.database_path)
template_service = TemplateService(
    database, settings.template_root, BASE.parent / "generator", settings.max_upload_mb
)
service = JobService(database, settings, template_service)
templates = Jinja2Templates(directory=str(BASE / "templates"))


async def cleanup_loop():
    while True:
        await asyncio.sleep(3600)
        await asyncio.to_thread(service.cleanup_expired)


@asynccontextmanager
async def lifespan(app):
    database.initialize()
    if not database.list_addresses():
        from generator.generate_docs import ADDRESSES
        for name, address in ADDRESSES.items():
            database.upsert_address(
                name, address, "secondary", None, "needs_review", aliases=[name]
            )
        seed = BASE / "data" / "seed_addresses.json"
        if seed.exists():
            database.seed_json(seed)
    service.cleanup_expired()
    task = asyncio.create_task(cleanup_loop())
    yield
    task.cancel()
    with suppress(asyncio.CancelledError):
        await task


app = FastAPI(title="Tạo hồ sơ báo giá", lifespan=lifespan)
app.add_middleware(
    SessionMiddleware, secret_key=settings.secret_key,
    https_only=settings.secure_cookie, same_site="lax",
)
app.mount("/static", StaticFiles(directory=str(BASE / "static")), name="static")


@app.get("/health")
def health():
    database.initialize()
    return {"status": "ok"}


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse(request, "login.html", {"error": None})


@app.post("/login")
def login(request: Request, password: str = Form(...)):
    if not verify_password(password, settings.app_password):
        return templates.TemplateResponse(
            request, "login.html", {"error": "Mật khẩu không đúng"}, status_code=401
        )
    request.session.clear()
    request.session["authenticated"] = True
    csrf_token(request)
    return RedirectResponse("/", status_code=303)


@app.post("/logout")
def logout(request: Request, csrf: str = Form(...)):
    require_login(request)
    verify_csrf(request, csrf)
    request.session.clear()
    return RedirectResponse("/login", status_code=303)


@app.get("/", response_class=HTMLResponse)
def index(request: Request):
    require_login(request)
    return templates.TemplateResponse(request, "index.html", {
        "csrf": csrf_token(request),
        "template_sets": template_service.list_options(),
    })


@app.post("/jobs")
async def upload_job(
    request: Request,
    file: UploadFile = File(...),
    csrf: str = Form(...),
    template_set_id: str = Form(""),
    quote_template: Optional[UploadFile] = File(None),
    contract_template: Optional[UploadFile] = File(None),
    acceptance_template: Optional[UploadFile] = File(None),
):
    require_login(request)
    verify_csrf(request, csrf)
    try:
        job_id = await service.create_from_upload(
            file,
            template_set_id=template_set_id,
            template_uploads={
                "quote": quote_template,
                "contract": contract_template,
                "acceptance": acceptance_template,
            },
        )
    except ValueError as error:
        return templates.TemplateResponse(
            request, "index.html", {
                "csrf": csrf_token(request),
                "error": str(error),
                "template_sets": template_service.list_options(),
                "selected_template_set_id": template_set_id,
            },
            status_code=400,
        )
    return RedirectResponse(f"/jobs/{job_id}", status_code=303)


@app.get("/jobs/{job_id}", response_class=HTMLResponse)
def job_page(
    request: Request, job_id: str, template_result: str = "",
    template_name: str = "",
):
    require_login(request)
    job, units = database.get_job(job_id)
    if not job:
        raise HTTPException(404)
    return templates.TemplateResponse(request, "job.html", {
        "job": job,
        "units": units,
        "csrf": csrf_token(request),
        "template_result": template_result,
        "template_name": template_name,
    })


@app.post("/jobs/{job_id}/addresses")
def save_address(
    request: Request, job_id: str, unit_name: str = Form(...),
    address: str = Form(...), csrf: str = Form(...),
):
    require_login(request)
    verify_csrf(request, csrf)
    if not address.strip():
        raise HTTPException(400, "Địa chỉ không được để trống")
    database.upsert_address(unit_name, address.strip(), aliases=[unit_name])
    database.refresh_job_addresses(job_id)
    return RedirectResponse(f"/jobs/{job_id}", status_code=303)


@app.post("/jobs/{job_id}/generate")
async def start_generation(
    request: Request, job_id: str, background: BackgroundTasks, csrf: str = Form(...)
):
    require_login(request)
    verify_csrf(request, csrf)
    job, _ = database.get_job(job_id)
    if not job or job["status"] != "ready":
        raise HTTPException(409, "Job chưa sẵn sàng")
    background.add_task(service.generate, job_id)
    return RedirectResponse(f"/jobs/{job_id}", status_code=303)


@app.get("/jobs/{job_id}/download")
def download(request: Request, job_id: str):
    require_login(request)
    job, _ = database.get_job(job_id)
    if not job:
        raise HTTPException(410, "Job đã hết hạn")
    if job["status"] != "completed" or not job["output_path"]:
        raise HTTPException(409, "Output chưa sẵn sàng")
    path = Path(job["output_path"])
    if not path.is_file():
        raise HTTPException(410, "Output đã hết hạn")
    return FileResponse(path, filename="output.zip", media_type="application/zip")


@app.post("/jobs/{job_id}/templates")
def save_job_template(
    request: Request,
    job_id: str,
    template_name: str = Form(...),
    overwrite: bool = Form(False),
    csrf: str = Form(...),
):
    require_login(request)
    verify_csrf(request, csrf)
    job, units = database.get_job(job_id)
    if not job or job["status"] != "completed":
        raise HTTPException(409, "Chỉ có thể lưu template từ job đã hoàn tất")
    try:
        saved = template_service.save_snapshot(
            Path(job["template_snapshot_path"]), template_name, overwrite
        )
    except TemplateSetExists as error:
        return templates.TemplateResponse(request, "job.html", {
            "job": job,
            "units": units,
            "csrf": csrf_token(request),
            "overwrite_candidate": {
                "name": " ".join(template_name.split()),
                "existing_name": error.display_name,
            },
        })
    except ValueError as error:
        return templates.TemplateResponse(request, "job.html", {
            "job": job,
            "units": units,
            "csrf": csrf_token(request),
            "template_error": str(error),
        }, status_code=400)
    result = "overwritten" if overwrite else "saved"
    encoded_name = quote(saved["display_name"])
    return RedirectResponse(
        f"/jobs/{job_id}?template_result={result}&template_name={encoded_name}",
        status_code=303,
    )


@app.get("/addresses", response_class=HTMLResponse)
def addresses_page(request: Request, q: str = ""):
    require_login(request)
    return templates.TemplateResponse(request, "addresses.html", {
        "addresses": database.list_addresses(q), "q": q, "csrf": csrf_token(request),
    })


@app.post("/addresses")
def upsert_address(
    request: Request, name: str = Form(...), address: str = Form(...),
    source_url: str = Form(""), csrf: str = Form(...),
):
    require_login(request)
    verify_csrf(request, csrf)
    database.upsert_address(
        name.strip(), address.strip(), "manual", source_url.strip() or None, "verified"
    )
    return RedirectResponse("/addresses", status_code=303)

# Reusable Custom Template Sets Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Let users select a saved three-file template set, override any individual template for a job, and save a completed job's resolved set for later reuse.

**Architecture:** Add a `TemplateService` that owns validation, resolution, job snapshots, and persistent set storage. SQLite stores template-set metadata and the template identity attached to each job; generation receives explicit snapshot paths instead of discovering global files. FastAPI routes and Jinja templates expose selection, per-role overrides, and confirmed overwrite after successful generation.

**Tech Stack:** Python 3.12, FastAPI, SQLite, Jinja2, `openpyxl`, `python-docx`, `unittest`

---

## File map

- Create `webapp/app/template_sets.py`: template roles, validation, snapshot assembly, atomic persistent storage.
- Create `webapp/tests/test_template_sets.py`: focused service tests with small valid Office fixtures.
- Modify `webapp/app/config.py`: persistent template storage setting.
- Modify `webapp/app/db.py`: schema migration and template-set/job metadata methods.
- Modify `webapp/app/jobs.py`: accept template selection/overrides and generate from the snapshot.
- Modify `webapp/app/pipeline.py`: accept explicit template root and forward explicit Word paths.
- Modify `generator/generate_docs.py`: expose callable generation with explicit template paths.
- Modify `webapp/app/main.py`: form fields, set listing, and save/overwrite endpoint.
- Modify `webapp/templates/index.html`: selector and three optional upload controls.
- Modify `webapp/templates/job.html`: selected set display and post-completion save form.
- Modify `webapp/static/app.css`: compact styling for template controls and overwrite warning.
- Modify `webapp/tests/test_db.py`: migration and metadata behavior.
- Modify `webapp/tests/test_pipeline.py`: explicit template-path forwarding.
- Modify `webapp/tests/test_web.py`: end-to-end select, override, save, confirm overwrite, and reuse.

### Task 1: Persist template-set and job snapshot metadata

**Files:**
- Modify: `webapp/app/config.py`
- Modify: `webapp/app/db.py`
- Test: `webapp/tests/test_db.py`

- [ ] **Step 1: Write failing database tests**

Add tests that define the desired API:

```python
def test_template_sets_are_unique_by_normalized_name(self):
    first = self.db.create_template_set("Bộ Mới", "/templates/one")
    self.assertEqual(self.db.get_template_set(first)["display_name"], "Bộ Mới")
    with self.assertRaises(sqlite3.IntegrityError):
        self.db.create_template_set("  bộ mới  ", "/templates/two")

def test_overwrite_template_set_preserves_id_and_updates_path(self):
    set_id = self.db.create_template_set("Bộ A", "/templates/old")
    self.db.update_template_set(set_id, "Bộ A", "/templates/new")
    record = self.db.get_template_set(set_id)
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
```

Import `sqlite3` at the top of the test.

- [ ] **Step 2: Run tests and verify RED**

Run:

```bash
rtk python -m unittest webapp.tests.test_db -v
```

Expected: failures because the template-set methods and `create_job` parameters do not exist.

- [ ] **Step 3: Add the setting and schema**

Add to `Settings`:

```python
template_root: Path = Path(os.getenv("TEMPLATE_ROOT", "./.data/templates"))
```

Extend `SCHEMA`:

```sql
CREATE TABLE IF NOT EXISTS template_sets (
  id TEXT PRIMARY KEY,
  display_name TEXT NOT NULL,
  normalized_name TEXT NOT NULL UNIQUE,
  storage_path TEXT NOT NULL,
  created_at TEXT NOT NULL,
  updated_at TEXT NOT NULL
);
```

Add nullable `template_name` and `template_snapshot_path` columns to the `jobs`
table definition. Because deployed databases may already contain `jobs`, make
`Database.initialize()` inspect `PRAGMA table_info(jobs)` and execute the
required `ALTER TABLE` statements when either column is missing.

- [ ] **Step 4: Implement metadata methods**

Add `normalize_template_name()` in `db.py` using trimmed, collapsed,
case-folded whitespace. Implement `create_template_set`, `get_template_set`,
`find_template_set_by_name`, `list_template_sets`, and `update_template_set`.
Create inserts all table columns and returns the ID; get/find return one
`sqlite3.Row` or `None`; list orders case-insensitively by display name; update
changes display name, normalized name, storage path, and `updated_at`.

Use UUID strings for new IDs, UTC timestamps from `now_iso()`, and return the
ID from create/update operations. Extend `create_job` with optional
`template_name="Template mặc định"` and `template_snapshot_path=None`.

- [ ] **Step 5: Run database tests and verify GREEN**

Run:

```bash
rtk python -m unittest webapp.tests.test_db -v
```

Expected: all database tests pass.

- [ ] **Step 6: Commit**

```bash
rtk git add webapp/app/config.py webapp/app/db.py webapp/tests/test_db.py
rtk git commit -m "feat: persist template set metadata"
```

### Task 2: Build and verify the template service

**Files:**
- Create: `webapp/app/template_sets.py`
- Create: `webapp/tests/test_template_sets.py`

- [ ] **Step 1: Write valid fixture helpers and failing resolution tests**

Create minimal workbook/document bytes with `openpyxl.Workbook` and
`docx.Document`. Test this public interface:

```python
class TemplateServiceTests(unittest.IsolatedAsyncioTestCase):
    async def test_snapshot_inherits_base_and_overrides_one_role(self):
        snapshot = await self.service.create_snapshot(
            self.job_root,
            selected_set_id=None,
            uploads={"contract": upload_docx("custom.docx", "CUSTOM")},
        )
        self.assertEqual(load_workbook(snapshot / "quote.xlsx").active["A1"].value, "DEFAULT QUOTE")
        self.assertIn("CUSTOM", document_text(snapshot / "contract.docx"))
        self.assertIn("DEFAULT ACCEPTANCE", document_text(snapshot / "acceptance.docx"))

    async def test_rejects_invalid_role_file(self):
        with self.assertRaisesRegex(ValueError, "Hợp đồng"):
            await self.service.create_snapshot(
                self.job_root,
                None,
                {"contract": upload_bytes("bad.docx", b"not-a-zip")},
            )

    def test_save_requires_confirmation_before_overwrite(self):
        saved = self.service.save_snapshot(self.snapshot, "Bộ A", overwrite=False)
        with self.assertRaises(TemplateSetExists) as error:
            self.service.save_snapshot(self.snapshot, " bộ a ", overwrite=False)
        self.assertEqual(error.exception.set_id, saved["id"])
```

Also test wrong extensions, oversized uploads, unknown selected IDs, reserved
`Template mặc định`, and snapshot isolation after overwrite.

- [ ] **Step 2: Run tests and verify RED**

Run:

```bash
rtk python -m unittest webapp.tests.test_template_sets -v
```

Expected: import failure because `webapp.app.template_sets` does not exist.

- [ ] **Step 3: Implement constants and validation**

Create:

```python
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
```

`TemplateService` receives `database`, `storage_root`, `default_root`, and
`max_upload_mb`. Resolve the current default filenames with the same patterns
used by the generators, but copy them to canonical role filenames.

Read at most `max_upload_mb * 1024 * 1024 + 1` bytes per upload. Check filename
extension and `PK` signature, write to a temporary file, then open `.xlsx` with
`load_workbook(path, read_only=True)` and `.docx` with `Document(path)`. Raise a
Vietnamese `ValueError` containing the role label.

- [ ] **Step 4: Implement snapshots and atomic saves**

`create_snapshot(job_root, selected_set_id, uploads)` must:

1. Resolve the default or saved base directory.
2. Build `job_root / "templates.pending"` with all three canonical files.
3. Replace roles supplied by valid uploads.
4. Verify all three files again.
5. Atomically rename to `job_root / "templates"`.
6. Return `(snapshot_path, resolved_display_name)`.

`save_snapshot(snapshot, display_name, overwrite)` must reject a blank or
reserved name, copy all three files into a temporary sibling directory, and
atomically install it. On an existing normalized name, raise
`TemplateSetExists` unless `overwrite=True`; overwrite all three files while
preserving the set ID.

- [ ] **Step 5: Run service tests and verify GREEN**

Run:

```bash
rtk python -m unittest webapp.tests.test_template_sets -v
```

Expected: all template service tests pass without warnings.

- [ ] **Step 6: Commit**

```bash
rtk git add webapp/app/template_sets.py webapp/tests/test_template_sets.py
rtk git commit -m "feat: add reusable template set service"
```

### Task 3: Make generation use explicit job snapshot files

**Files:**
- Modify: `generator/generate_docs.py`
- Modify: `webapp/app/pipeline.py`
- Modify: `webapp/app/jobs.py`
- Test: `webapp/tests/test_pipeline.py`
- Test: `webapp/tests/test_template_sets.py`

- [ ] **Step 1: Write failing explicit-path tests**

Add a pipeline test that patches the document-generation callable and asserts:

```python
generate_job(
    source_path,
    output_root,
    addresses,
    template_root=custom_templates,
)
mock_generate_documents.assert_called_once_with(
    manifest_path=output_root / "manifest.json",
    output=output_root,
    addresses_path=output_root / "addresses.json",
    contract_template=custom_templates / "contract.docx",
    acceptance_template=custom_templates / "acceptance.docx",
)
```

Add a job-service test asserting that `generate_job` receives
`Path(job["template_snapshot_path"])`.

- [ ] **Step 2: Run focused tests and verify RED**

Run:

```bash
rtk python -m unittest webapp.tests.test_pipeline webapp.tests.test_template_sets -v
```

Expected: failures because Word generation still uses module defaults and
`JobService.generate` does not pass a snapshot.

- [ ] **Step 3: Expose a callable Word generator**

Refactor `generator/generate_docs.py` so CLI parsing remains in `main()`.
Introduce `generate_documents(manifest_path, output, addresses_path=None,
contract_template=CONTRACT_TEMPLATE,
acceptance_template=ACCEPTANCE_TEMPLATE)`. Move the complete current manifest
load, address merge, per-unit `make_document` loop, and manifest rewrite into
that function. Replace both module-level template references in the loop with
the two parameters. `main()` parses arguments and calls the function once.

- [ ] **Step 4: Pass canonical snapshot files through the pipeline**

In `generate_job`, require `template_root`, use
`template_root / "quote.xlsx"` for `build_quote`, and call
`generate_documents` with `contract.docx` and `acceptance.docx`. Remove the
subprocess call to `generate_docs.py`; keep packaging as a subprocess.

In `JobService.generate`, pass
`template_root=Path(job["template_snapshot_path"])`.

- [ ] **Step 5: Run focused and existing generation tests**

Run:

```bash
rtk python -m unittest webapp.tests.test_pipeline webapp.tests.test_template_sets -v
```

Expected: all focused tests pass.

- [ ] **Step 6: Commit**

```bash
rtk git add generator/generate_docs.py webapp/app/pipeline.py webapp/app/jobs.py webapp/tests/test_pipeline.py webapp/tests/test_template_sets.py
rtk git commit -m "refactor: generate from job template snapshots"
```

### Task 4: Accept selection and per-file overrides when creating a job

**Files:**
- Modify: `webapp/app/main.py`
- Modify: `webapp/app/jobs.py`
- Modify: `webapp/templates/index.html`
- Modify: `webapp/static/app.css`
- Modify: `webapp/tests/test_web.py`

- [ ] **Step 1: Write failing web tests**

Set `TEMPLATE_ROOT` before importing `main`. Add tests asserting:

```python
def test_home_lists_default_and_saved_template_sets(self):
    response = self.client.get("/")
    self.assertIn("Template mặc định", response.text)
    self.assertIn('name="template_set_id"', response.text)
    self.assertIn('name="quote_template"', response.text)
    self.assertIn('name="contract_template"', response.text)
    self.assertIn('name="acceptance_template"', response.text)

def test_create_job_snapshots_individual_override(self):
    response = self.post_job(
        template_set_id="",
        contract_template=("custom.docx", valid_docx_bytes("CUSTOM")),
    )
    job, _ = database.get_job(job_id_from(response))
    snapshot = Path(job["template_snapshot_path"])
    self.assertIn("CUSTOM", document_text(snapshot / "contract.docx"))
    self.assertTrue((snapshot / "quote.xlsx").is_file())
    self.assertTrue((snapshot / "acceptance.docx").is_file())
```

Add invalid-upload and unknown-set cases that expect HTTP 400 and no new job
directory.

- [ ] **Step 2: Run web tests and verify RED**

Run:

```bash
rtk python -m unittest webapp.tests.test_web -v
```

Expected: new controls are missing and the `/jobs` endpoint ignores overrides.

- [ ] **Step 3: Wire the service into application startup**

Instantiate `TemplateService(database, settings.template_root, FORMAT_ROOT,
settings.max_upload_mb)`. Ensure `storage_root` exists during lifespan.

Have `index()` pass `template_sets=template_service.list_options()` and preserve
that context on validation errors.

- [ ] **Step 4: Extend job creation**

Change the route signature to accept:

```python
template_set_id: str = Form(""),
quote_template: UploadFile | None = File(None),
contract_template: UploadFile | None = File(None),
acceptance_template: UploadFile | None = File(None),
```

Pass these to `JobService.create_from_upload`. Inside the service, create the
snapshot before the database record, remove the job directory on any validation
failure, and record the resolved template name/path in `create_job`.

- [ ] **Step 5: Add the UI controls**

In `index.html`, render a `<select name="template_set_id">` with the default
option first, then the saved sets. Add three optional file inputs with correct
`accept` values and explanatory text: an uploaded role overrides the selected
set; an omitted role inherits it.

Add only the CSS needed for a responsive `.template-grid`, `select`, and
`.field-help`.

- [ ] **Step 6: Run web tests and verify GREEN**

Run:

```bash
rtk python -m unittest webapp.tests.test_web -v
```

Expected: all web tests pass.

- [ ] **Step 7: Commit**

```bash
rtk git add webapp/app/main.py webapp/app/jobs.py webapp/templates/index.html webapp/static/app.css webapp/tests/test_web.py
rtk git commit -m "feat: upload per-file template overrides"
```

### Task 5: Save, confirm overwrite, and reuse completed template sets

**Files:**
- Modify: `webapp/app/main.py`
- Modify: `webapp/templates/job.html`
- Modify: `webapp/tests/test_web.py`

- [ ] **Step 1: Write failing save and overwrite tests**

Add end-to-end tests:

```python
def test_completed_job_can_save_and_reuse_resolved_template_set(self):
    job_url = self.create_and_complete_job(contract_text="CUSTOM")
    page = self.client.get(job_url)
    csrf = csrf_from(page)
    saved = self.client.post(
        f"{job_url}/templates",
        data={"csrf": csrf, "template_name": "Bộ tháng 7"},
        follow_redirects=True,
    )
    self.assertIn("Đã lưu template “Bộ tháng 7”", saved.text)
    home = self.client.get("/")
    self.assertIn("Bộ tháng 7", home.text)

def test_duplicate_name_requires_explicit_overwrite(self):
    job_url = self.create_and_complete_job()
    self.save_template(job_url, "Bộ A")
    duplicate = self.save_template(job_url, " bộ a ", follow_redirects=True)
    self.assertIn("Xác nhận ghi đè", duplicate.text)
    confirmed = self.save_template(
        job_url, "Bộ A", overwrite="1", follow_redirects=True
    )
    self.assertIn("Đã ghi đè template “Bộ A”", confirmed.text)
```

Also assert unauthenticated/invalid-CSRF requests fail, default name is
reserved, and non-completed jobs receive HTTP 409.

- [ ] **Step 2: Run web tests and verify RED**

Run:

```bash
rtk python -m unittest webapp.tests.test_web -v
```

Expected: 404 for the new save endpoint and no save form on completed jobs.

- [ ] **Step 3: Implement the save endpoint**

Add:

```python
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
        return render_job(
            request, job, units,
            overwrite_candidate={
                "name": template_name,
                "existing_name": error.display_name,
            },
        )
    result = "overwritten" if overwrite else "saved"
    return RedirectResponse(
        f"/jobs/{job_id}?template_result={result}&template_name={quote(saved['display_name'])}",
        status_code=303,
    )
```

On `TemplateSetExists`, re-render `job.html` with
`overwrite_candidate={"name": template_name, "existing_name": error.display_name}`.
On success, redirect to the job URL with a short query-string success code so a
refresh does not resubmit the form.

- [ ] **Step 4: Render traceability and save/confirmation UI**

Show `Template: {{ job.template_name }}` near job metadata. For completed jobs,
render the name input and save button. When `overwrite_candidate` exists, render
a warning naming the existing set and a second form carrying
`overwrite=1`. Do not expose save controls for other statuses.

- [ ] **Step 5: Run web tests and verify GREEN**

Run:

```bash
rtk python -m unittest webapp.tests.test_web -v
```

Expected: all save, confirmation, security, and existing ZIP tests pass.

- [ ] **Step 6: Commit**

```bash
rtk git add webapp/app/main.py webapp/templates/job.html webapp/tests/test_web.py
rtk git commit -m "feat: save and reuse completed template sets"
```

### Task 6: Full regression and deployment checks

**Files:**
- Modify: `HUONG_DAN_SU_DUNG.md`
- Modify: `webapp/README_COOLIFY.md`

- [ ] **Step 1: Document persistent storage and user flow**

Document `TEMPLATE_ROOT`, the requirement to persist `.data/templates` in
deployment, selection/override precedence, confirmed overwrite, and the fact
that arbitrary structural template changes may fail generator validation.

- [ ] **Step 2: Run the complete automated suite**

Run:

```bash
rtk python -m unittest discover -s webapp/tests -v
rtk node --test generator/tests/generator.test.mjs
```

Expected: every test passes with no warnings or tracebacks.

- [ ] **Step 3: Run static and repository checks**

Run:

```bash
rtk python -m compileall generator webapp/app
rtk git diff --check
rtk git status --short
```

Expected: compilation succeeds, `git diff --check` is empty, and status contains
only intended documentation changes.

- [ ] **Step 4: Perform a real smoke test**

Start the app with temporary `DATABASE_PATH`, `WORK_ROOT`, and `TEMPLATE_ROOT`.
In the browser:

1. Log in.
2. Upload `generator/fix.xlsx` and override one Word template.
3. Generate and download a ZIP.
4. Save the resolved set as `Smoke test`.
5. Create another job by selecting `Smoke test` without uploading overrides.
6. Confirm both jobs complete and the second output uses the saved set.

Expected: 63 UTF-8 ZIP entries for the current 21-unit source and no default
Xóm Chiếu data leaking into other units.

- [ ] **Step 5: Commit documentation**

```bash
rtk git add HUONG_DAN_SU_DUNG.md webapp/README_COOLIFY.md
rtk git commit -m "docs: explain reusable template sets"
```

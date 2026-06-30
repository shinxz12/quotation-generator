# Coolify Quotation Tool Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a password-protected FastAPI application that accepts `fix.xlsx`, resolves addresses from persistent SQLite, generates verified document sets, and returns a Windows-compatible ZIP.

**Architecture:** The FastAPI app owns authentication, jobs, SQLite and HTML. Existing Node/Python generators become parameterized command-line workers operating inside a job directory. A single in-process lock serializes generation; a periodic cleanup task removes expired job files and rows.

**Tech Stack:** Python 3.12, FastAPI, Starlette sessions, Jinja2, stdlib SQLite, Node.js, `@oai/artifact-tool`, python-docx, LibreOffice, Docker.

---

### Task 1: Parameterize the generation pipeline

**Files:**
- Modify: `new_format/generate_quotes.mjs`
- Modify: `new_format/generate_docs.py`
- Modify: `new_format/validate_outputs.py`
- Modify: `new_format/package_for_windows.py`
- Test: `new_format/tests/generator.test.mjs`
- Create: `new_format/tests/test_pipeline.py`

- [ ] Add failing tests for arbitrary input/output/template/address paths.
- [ ] Run tests and verify failures are caused by fixed paths.
- [ ] Add CLI arguments and an address snapshot JSON input.
- [ ] Run tests and generate the existing 21-set fixture successfully.

### Task 2: Add SQLite repository and seeded addresses

**Files:**
- Create: `webapp/app/db.py`
- Create: `webapp/app/normalization.py`
- Create: `webapp/data/seed_addresses.json`
- Create: `webapp/tests/test_db.py`

- [ ] Add failing tests for NFC/name normalization, aliases, address upsert and job expiry.
- [ ] Implement stdlib SQLite schema/migrations and repository functions.
- [ ] Seed current known addresses with source/verification metadata.
- [ ] Verify tests pass against a temporary database.

### Task 3: Add FastAPI authentication and upload analysis

**Files:**
- Create: `webapp/app/main.py`
- Create: `webapp/app/auth.py`
- Create: `webapp/app/jobs.py`
- Create: `webapp/templates/login.html`
- Create: `webapp/templates/index.html`
- Create: `webapp/templates/job.html`
- Create: `webapp/static/app.css`
- Create: `webapp/tests/test_web.py`

- [ ] Add failing tests for login, protected routes, XLSX validation and missing-address blocking.
- [ ] Implement session authentication and CSRF.
- [ ] Implement safe job directories and parser subprocess orchestration.
- [ ] Implement HTML pages and address-completion forms.
- [ ] Verify web tests pass.

### Task 4: Add generation, download and cleanup

**Files:**
- Modify: `webapp/app/jobs.py`
- Modify: `webapp/app/main.py`
- Create: `webapp/app/cleanup.py`
- Modify: `webapp/tests/test_web.py`

- [ ] Add failing tests for ready/generating/completed state transitions.
- [ ] Implement serialized generator execution and manifest address snapshots.
- [ ] Implement validated ZIP download and `410 Gone` expiry behavior.
- [ ] Implement startup/hourly 24-hour cleanup.
- [ ] Verify end-to-end test passes.

### Task 5: Containerize for Coolify

**Files:**
- Create: `Dockerfile`
- Create: `.dockerignore`
- Create: `requirements.txt`
- Create: `docker-compose.yml`
- Create: `webapp/README_COOLIFY.md`

- [ ] Define reproducible Python/Node/LibreOffice/font image.
- [ ] Add `/data` and `/work` mounts, environment variables and health check.
- [ ] Build container.
- [ ] Run container smoke test.

### Task 6: Final verification

- [ ] Run all Node and Python tests.
- [ ] Execute upload → missing address → save address → generate → download.
- [ ] Verify ZIP NFC/UTF-8/CRC and cross-document totals.
- [ ] Verify cleanup preserves SQLite addresses.
- [ ] Render representative generated Excel and Word output.

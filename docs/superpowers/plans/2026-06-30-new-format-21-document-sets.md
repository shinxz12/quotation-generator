# New Format 21 Document Sets Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Generate and verify 21 complete quotation/contract/acceptance sets from `new_format/fix.xlsx`.

**Architecture:** A focused Python generator reads formula structure and cached values from the source workbook, normalizes each unit into a typed data model, then copies and patches the three Xóm Chiếu templates. A separate validator reopens all outputs and compares their financial values and identifying text with a JSON manifest created from the source.

**Tech Stack:** Bundled Python 3, `openpyxl`, `python-docx`, OOXML ZIP/XML patching, `@oai/artifact-tool` for Excel inspection/rendering, LibreOffice document renderer.

---

### Task 1: Lock source parsing and financial rules

**Files:**
- Create: `new_format/tests/test_generator.py`
- Create: `new_format/generate_sets.py`

- [ ] **Step 1: Write failing tests**

Add tests asserting that parsing `fix.xlsx` yields 21 units, that Xóm Chiếu resolves to source row 109 and total-after-VAT 3,628,800, that every detail amount equals quantity times unit price, and that every unit total reconciles to the rows referenced by its source formulas.

- [ ] **Step 2: Run tests and verify RED**

Run: bundled Python `-m unittest new_format.tests.test_generator -v`.
Expected: import failure because `new_format.generate_sets` does not exist.

- [ ] **Step 3: Implement minimal parser**

Implement `get_formula_rows()`, `parse_source()`, `assign_contract_numbers()`, and Vietnamese number conversion. Read `fix.xlsx` twice (`data_only=False` and `data_only=True`) and use the unit-total formula references rather than fixed row offsets.

- [ ] **Step 4: Run tests and verify GREEN**

Run the same unittest command.
Expected: all parser and reconciliation tests pass.

### Task 2: Map and patch the three templates

**Files:**
- Modify: `new_format/tests/test_generator.py`
- Modify: `new_format/generate_sets.py`

- [ ] **Step 1: Add failing template tests**

Assert that a single generated Xóm Chiếu set contains all source line items, correct numeric and written totals, correct date, correct contract number, and no unresolved template markers.

- [ ] **Step 2: Run tests and verify RED**

Expected: failure because generation functions are absent.

- [ ] **Step 3: Implement template writers**

Implement `build_quote()`, `build_contract()`, and `build_acceptance()`. Preserve original template styling and relationships; replace identifying text globally and rebuild only the dynamic item tables/rows required by each unit.

- [ ] **Step 4: Run tests and verify GREEN**

Expected: single-set structural tests pass.

### Task 3: Generate all 21 sets and manifest

**Files:**
- Modify: `new_format/tests/test_generator.py`
- Modify: `new_format/generate_sets.py`
- Create: `new_format/output/manifest.json`
- Create: 63 final artifacts under `new_format/output/<DDMM>_<unit>/`

- [ ] **Step 1: Add failing batch tests**

Assert 21 output directories, exactly three deliverables per directory, unique contract numbers within each date, and complete manifest coverage.

- [ ] **Step 2: Run tests and verify RED**

Expected: batch-count assertions fail before generation.

- [ ] **Step 3: Implement and run batch generation**

Create a clean output tree without changing the four source/template files. Write one manifest record per unit containing source row, date, contract number, item totals, pre-tax, VAT, and after-tax values.

- [ ] **Step 4: Run tests and verify GREEN**

Expected: all batch tests pass.

### Task 4: Numeric and structural QA

**Files:**
- Create: `new_format/validate_outputs.py`
- Create: `new_format/tests/test_outputs.py`

- [ ] **Step 1: Add failing validation tests**

Require all three documents for every unit to expose the same unit name, contract number, and after-VAT amount as the manifest. Scan Excel formulas for `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, and `#N/A`.

- [ ] **Step 2: Run tests and verify RED**

Expected: import failure until validator exists.

- [ ] **Step 3: Implement validator**

Reopen XLSX/DOCX outputs, extract text and workbook values, compare against the manifest, and print a compact 21-row reconciliation report. Exit non-zero on any mismatch.

- [ ] **Step 4: Run tests and verify GREEN**

Expected: 21/21 sets reconcile and no formula-error tokens are found.

### Task 5: Visual verification

**Files:**
- Modify as needed: generated artifacts or template writer logic
- Create internally: `.tmp/new_format_qa/`

- [ ] **Step 1: Render every quotation**

Use `@oai/artifact-tool` to render the used range of all 21 XLSX files.

- [ ] **Step 2: Render every DOCX**

Use the documents skill `render_docx.py` with bundled Python and stable `TMPDIR` for all 42 Word documents.

- [ ] **Step 3: Inspect all rendered pages**

Create contact sheets for efficient review, then inspect full-resolution pages for any suspicious set. Check clipping, tables, page breaks, stale Xóm Chiếu text, and unreadable values.

- [ ] **Step 4: Repair and rerun verification**

Patch generator logic, regenerate affected artifacts, rerun numeric validation, and rerender until all output is legible and consistent.

### Task 6: Final verification and handoff

**Files:**
- Final: `new_format/output/`

- [ ] **Step 1: Run the full test suite**

Run bundled Python unittest discovery for `new_format/tests`.
Expected: all tests pass.

- [ ] **Step 2: Run final output validator**

Expected: 21/21 complete sets, 63/63 files, zero numeric mismatches.

- [ ] **Step 3: Confirm source files unchanged**

Compare hashes captured before generation with hashes after generation for `fix.xlsx` and all three templates.

- [ ] **Step 4: Deliver output**

Link `new_format/output/` and summarize counts and validation results.

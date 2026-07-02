# Reusable Custom Template Sets Design

## Goal

Allow an authenticated user to select a previously saved template set, optionally
override any of its three files for the current job, and save the resolved set
under a reusable name after generation completes.

Each resolved set always contains:

- one quotation workbook (`.xlsx`);
- one service contract (`.docx`);
- one acceptance record (`.docx`).

The existing files in `generator/` remain the immutable default set.

## User experience

### Create a job

The home page keeps the required source-data upload and adds:

1. A template-set selector. `Template mặc định` is selected initially.
2. Three optional file inputs:
   - quotation template (`.xlsx`);
   - service-contract template (`.docx`);
   - acceptance-record template (`.docx`).

For each template role, an uploaded file overrides the corresponding file from
the selected set. A role without an upload inherits the selected set's file.
The page explains this precedence directly beside the controls.

Submitting the form creates a job-local snapshot containing exactly three
canonical files. Later edits or replacement of a saved set cannot change an
existing job.

### Generate and save

Generation uses only the job-local snapshot. The resolved template-set name is
shown on the job page for traceability.

After a job reaches `completed`, the page displays a `Lưu thành template` form.
The user enters a name, and the application saves the job snapshot as a complete
three-file set. Saving is optional and does not affect downloading the output.

If the normalized name already exists, the first submission returns a
confirmation state that names the existing set. A second submission with an
explicit overwrite flag replaces all three stored files and updates its
metadata. This avoids accidental replacement caused by a stale page or a
duplicate form submission.

The default set cannot be overwritten or deleted.

## Storage model

Saved files live outside the expiring job tree:

```text
.data/
└── templates/
    └── <template-set-id>/
        ├── quote.xlsx
        ├── contract.docx
        └── acceptance.docx
```

SQLite gains a `template_sets` table with a stable ID, display name,
case-insensitive normalized name, storage directory, creation timestamp, and
update timestamp. Names are trimmed, must contain at least one visible
character, and are unique by normalized name.

The `jobs` table records the selected/resolved template display name and the
job-local snapshot directory. The snapshot itself remains under the job
directory and follows the existing retention cleanup.

The built-in default is represented in application logic, not copied into the
database. Listing template sets returns the default first, followed by saved
sets ordered by display name.

## Components and responsibilities

### Template-set service

A focused template service will:

- identify the three immutable default files;
- list and resolve saved sets;
- validate an optional upload for each role;
- assemble a job snapshot from a base set plus per-file overrides;
- atomically create or overwrite a saved set from a completed job snapshot.

The service owns canonical filenames and path safety. Routes and the generation
pipeline receive resolved paths rather than searching the global `generator/`
directory.

### Job service and pipeline

`JobService.create_from_upload` accepts the selected set ID and three optional
template uploads. It validates the source workbook, resolves and snapshots the
templates, then records the job.

`JobService.generate` passes the snapshot directory to `generate_job`.
`generate_job` uses that directory for all three outputs. In particular, the
Word generator must receive explicit contract and acceptance paths instead of
falling back to module-level files in `generator/`.

Saving a set is a separate authenticated job action and is allowed only for a
completed, unexpired job whose snapshot still contains all three files.

### Routes and templates

The index route supplies the list of template sets. The create-job route accepts
the selected set and optional uploads. The job page supplies the resolved set
name and any overwrite-confirmation message.

A new POST endpoint under the job resource saves the resolved snapshot. It uses
the existing login and CSRF protections.

No template deletion or rename UI is included in this version.

## Validation and failure behavior

All uploads use the existing configured upload-size limit per file.

- The quotation template must have an `.xlsx` filename, ZIP signature, and be
  readable by `openpyxl`.
- Both Word templates must have `.docx` filenames, ZIP signatures, and be
  readable by `python-docx`.
- The selected saved set must exist when the form is submitted.
- A snapshot must resolve all three roles before the job is recorded.

Invalid template input returns the home page with a role-specific Vietnamese
error and does not create a partial job or saved set. Temporary files are
removed after a failed operation.

Saving uses a temporary sibling directory followed by an atomic rename. On
overwrite, the database metadata changes only after the replacement directory
is complete. An error leaves the previous saved set usable.

Uploaded templates may still be structurally incompatible with the current
fixed replacement anchors or dynamic table positions. The existing generation
and output validation catches those failures and marks the job `failed` with
the error message; this version does not attempt to infer arbitrary document
layouts.

## Security and lifecycle

- All new mutation endpoints require authentication and CSRF validation.
- Client filenames are never used as filesystem paths.
- Set IDs are generated by the server, and resolved paths are constrained to
  the configured template storage root.
- Template snapshots are deleted with expired jobs.
- Saved sets persist independently of job retention.
- Existing output ZIP behavior is unchanged and never includes source
  templates.

## Testing

Automated tests will cover:

- the default set being selected when no custom input is provided;
- selecting a saved set without overrides;
- overriding each role independently while inheriting the other two;
- snapshot isolation after a saved set is overwritten;
- rejection of wrong extensions, invalid Office archives, oversized files, and
  unknown set IDs;
- saving a completed job as a complete three-file set;
- duplicate-name confirmation and explicit overwrite;
- protection of the reserved default name;
- refusal to save incomplete, expired, or non-completed jobs;
- generation receiving and using the job snapshot for both Excel and Word;
- authentication and CSRF enforcement on the save action;
- cleanup removing job snapshots while preserving saved sets.

The end-to-end web test will create a job with at least one override, generate a
valid ZIP, save the resolved set, and create a second job by selecting that
single saved set.

## Out of scope

- deleting or renaming saved sets;
- version history or rollback for overwritten sets;
- sharing/exporting a set as a ZIP;
- editing Office documents in the browser;
- automatically adapting generator anchors to arbitrary template layouts.

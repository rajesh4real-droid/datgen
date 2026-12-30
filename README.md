# DatGen V5 — Master template library edition

**Start with QUICK_START_V5.md**. V5 extends the existing V4 project workflow and retains the V4.1 database diagnostics and V4.2 differential-pressure template matching fixes. The original V4 workflow reference below remains applicable; use the V5 quick-start for the current deployment and master-library functions.

# Instrument Datasheet Generator V4 — Projects & Instrument Type Packages

This is the upgrade to V3 for the existing Render Docker service. It retains the original Excel-oriented workflow while adding persistent, project-scoped data and independently assigned instrument templates. It uses your own editable Excel layouts. The sample project is synthetic.

## QUICK DEPLOYMENT — EXISTING RENDER SERVICE (datgen)

**Important:** Before replacing V3, download existing generated files and keep your original Instrument Index, parameters, allocation lists and templates. V3's single temporary workspace is not a V4 persistent project. Reimport the original files into a V4 project. This release does not automatically migrate a live V3 filesystem from another deployment.

### 1. Create permanent storage (Supabase PostgreSQL)
1. Go to https://supabase.com and create a project in your own account. Select a suitable region. Save the database password in a password manager.
2. In the Supabase project dashboard, click **Connect**. Choose **Session pooler** (port 5432), which supports IPv4 connections. Copy its PostgreSQL connection URI, replacing the database-password placeholder with your own database password. URL-encode special password characters if necessary.
3. Example structure (not a valid credential):
   `postgresql://postgres.PROJECT_REF:ENCODED_PASSWORD@POOLER_HOST:5432/postgres`
4. You do not need to run SQL manually, create a Storage bucket, or expose any database API key. The app creates the private `datagen_private` schema and tables automatically on the first project API request using the database connection. TLS is required. Use a dedicated Supabase project for this app. The connection string remains exclusively on the backend.

**Architecture choice:** To simplify installation, the V4 system uses PostgreSQL for both data and private file bytes (uploaded Excel files, original revisions and generated ZIP archives). No local filesystem data is needed after a restart. This differs from the earlier proposal of separate Supabase Storage plus Auth; those services are not required for V4. PostgreSQL's total storage limit includes those files. For higher volume, a separate object store and paid infrastructure are recommended.

### 2. Update the GitHub repository
- Extract the V4 ZIP to a folder on your PC.
- In your existing **datgen** repository upload and replace the extracted contents at the repository root: Dockerfile, requirements.txt, server.py, engine.py, automap.py, NEW storage.py, and the complete static folder.
- Upload **files and directories, not the ZIP itself**. Check that `static/index.html`, `static/app.js` and `static/style.css` exist inside the folder named static. Include README and optional tests. Do not upload .env or any database credentials, original engineering data, or workspace folder.
- Commit the changes.

### 3. Render Environment
Use the existing Docker web service (no need to create a second Render website). Keep the existing application login environment variables, preferably rotate a previously shared password:
- APP_USERNAME: your existing username
- APP_PASSWORD: a strong unique password, **at least 16 characters**
- DATABASE_URL: the complete Supabase session-pooler PostgreSQL URI
Do not set the variable name to the username or database URL. The names above are keys, and your actual secret values go in the Value column.
Save and deploy the latest commit. Dockerfile is included; default root directory is the repository root. The application listens on the Render-provided PORT. Health check: /healthz (container liveness, not database readiness).

If DATABASE_URL is missing on Render, project APIs refuse to use temporary storage. If the database is unavailable, the app reports an error instead of silently creating an empty project. Check connectivity, password, session-pooler host, and Supabase project status, then reopen. A fresh project list is initially empty: create a new project or demo.

**Free-tier capacity:** Check current plan limits and eligibility. At the time of packaging, Supabase free has 500 MB database and may pause after a week of inactivity. PostgreSQL here stores file bytes too, so keep backups and remove old output runs when needed; original inputs are retained. Render free instances may sleep and PDF conversion may hit memory/request limits. This deployment is a single shared-password workspace, not a multi-user role-based production system. Do not put confidential client data on a trial deployment without organizational authorization/security review. Use a private repo, HTTPS, independent backups, and paid production capacity/data retention as required.

Official docs:
- https://supabase.com/docs/guides/database/connecting-to-postgres
- https://supabase.com/pricing
- https://render.com/docs/disks

## Project workflow

My projects → New Project → Project & inputs → Multi-tag groups → Templates & mapping → Validate & review → Preview & export.

- Each project has a separate immutable UUID, editable project details, index, process and additional parameters, allocations, template file revisions, field mapping, type options and output archives.
- Save project explicitly; navigating to another workflow step saves changes, as do imports, mapping/validation, preview and generation. Stale-tab optimistic version checks prevent silent overwrites. Return to project register and reopen before editing again after conflicts.
- Duplicate a project (copies current input/configuration, not output history) or Reuse templates (copies template files/configuration, without tags/allocations/overrides/results). This is how a standard template set can be reused across clients.
- Archive keeps data read-only; Restore reactivates it. Download all current project data, original source files and output archives via Backup. Restore backup creates a **new** project, never overwrites an existing one. Backups and generated packages are limited to 65 MB; remove/download older output runs first if backup exceeds limit. Backup is not a replacement for independent database backup.
- Uploaded file history downloads original sources; output history downloads previous runs or removes selected old archives to free backend storage. Database storage is durable across Render restarts, not an unconditional retention SLA. DB free-tier pauses/deletion/quotas are external risks.

## Instrument-type templates — cover and auxiliary roles

Upload your **existing editable Excel** files. Use original, approved engineering requirements rather than the illustrative data.
1. Upload Instrument Index (auto header detection; specify worksheet if necessary).
2. In Templates & mapping → Instrument type template library choose **Add instrument type**, enter a unique template code equal to the Device Type in the index or an explicit match code, enter the description, choose the common template workbook and worksheet. Examples: TT, PT, FT-MAG, CV, or your custom device code. This also replaces an existing common template with that code. Alternatively upload one multi-sheet workbook: conventional names such as TT, TT_Notes, TT_Divider, TT_Annexure are auto-detected; review the registry.
3. Select Configure beside the common template. Upload its divider, general notes, tag-list annexure and optional unique-item schedule independently. Configure capacity, original print layout, extra annexure fields and fallback notes per type.
4. Project cover is shared across combined output. Project-wide notes/divider/annexure/item templates are optional fallbacks. Resolution order: exact instrument template code, then project-wide fallback, then generated auxiliary sheet.
5. Default common sheet is one per datasheet group. Indexed positions and repeating row layouts are supported for multi-tag positional templates. For repeated annexure tables include a recognizable tag heading, clear engineering field headings on the same header row, and preformatted blank body rows. The tool uses the worksheet's repeat area/capacity; extra pages are created as needed. Explicit <<TagNo>>, <<Service>>, <<PageNo>> and <<TotalPages>> placeholders and adjacent styled blank value cells are supported.
6. In the common datasheet, literal REFER TAG LIST/SEE ANNEXURE cells are retained; label matching identifies annexure fields. Common technical constants are retained. Variable values become REFER TAG LIST. A custom annexure missing referenced columns receives supplemental annexure pages, not silently omitted data. If a field is unavailable, it is warning/TBC rather than fabricated. User can review mappings or edit them manually. No unit conversions or engineering sizing calculations are performed.
7. Field Mapping can be project-wide (empty Scope) or per common-template code (Scope column). Existing approved mappings are preserved where possible. Source fields with ambiguous aliases or units require review. Index/parameters joined by tag number or document as configured. Optional overrides per tag and unique-item schedule remain available.

## Output

- Individual: Cover → instrument divider → general notes → common datasheet → instrument-specific tag list annexure → optional unique-item schedule.
- Combined: shared project cover, generated datasheet index, and sections per datasheet group.
- Excel and PDF options, generate selected/all, validation and automatic mapping reports. Download output ZIP; also retained in the selected project's history.
- Excel retains native cell styles, merged cells, row heights, column widths, supported raster images, and print settings; special objects (charts/shapes, external links, macros, uncommon fonts) may not be faithfully copied. Browser preview is simplified. PDF via LibreOffice in Docker; inspect page output before issue. Page numbering/index assumes one printed page per worksheet, so multipage individual template worksheets require manual verification.
- Current guardrails: 35 MB per upload, 15,000 data rows per source list, 500 allocated tags per generation, 65 MB generated or backup ZIP; use batches for large projects. Free Render can time out on long multi-PDF requests; try XLSX first. The app retains successful generated ZIPs only after persistent database commit.

## Local use and testing

Python 3.12, install requirements, set APP_USERNAME and APP_PASSWORD (16+ characters), run `python server.py`. Without DATABASE_URL outside Render, local SQLite persists under DATASHEET_DATA (default workspace). On Render DATABASE_URL is required. Use only one Uvicorn worker as configured; the app uses optimistic DB version checks plus in-process generation lock.
For a local development test, install httpx (TestClient) in addition to requirements, then run:
`PYTHONPATH=. python tests/test_workflow.py`
Tests verify project isolation, type-specific notes/divider/annexure with different columns, annexure capacity/pagination, Excel individual and combined output, cache removal, output history, project copy, archive/reactivate, backup/restore, conflict detection and source isolation. PostgreSQL adapter requires your own live Supabase database for final deployment verification; no live database or Render account credentials are bundled.

### Deployment smoke test
1. Create demo project; validate and export XLSX, then PDF if free-tier permits.
2. Create a second empty project and confirm it has no first-project tags.
3. Open the original, verify output history; restart/redeploy Render and verify the same project and saved run are still present.
4. Download backup and restore as a separate test project. Once successful use your authorized data.

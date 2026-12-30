# DatGen V5 — Deployment and operating guide

## Upgrade the existing datgen Render service (no new database)
1. In your current DatGen, use **My projects → Backup** for every important project. Keep the backups off-site.
2. Extract the V5 ZIP. Upload the extracted files at the ROOT of the existing datgen GitHub repository. Replace the Python files, Dockerfile, requirements.txt and the complete static directory (index.html, app.js, style.css). The ZIP itself is not deployable.
3. Commit changes. Keep your existing Render environment keys and values: APP_USERNAME, APP_PASSWORD, DATABASE_URL, DATABASE_PASSWORD (if the connection string contains [YOUR-DATABASE-PASSWORD]). Never store passwords in GitHub.
4. In Render choose Manual Deploy → Clear build cache & deploy. Wait until live and open the same application URL. Refresh your browser.
5. Confirm the footer says V5, and existing projects are still visible. No schema deletion, new Supabase project, or SQL script is required. The new master library is created on first access in the existing database.

## First-time master library
- My projects → Master template library. It is initially empty; no client templates or user data are bundled.
- Optional: Master reference inputs → import your authorized standard Instrument Index as a mapping reference. These tags are NOT copied to new projects.
- Under Templates & mapping, Add instrument type; assign the correct code and exact common worksheet. For each type, Configure and upload its own notes, divider, annexure and optional unique-item schedule. Upload a shared cover separately.
- Run automatic mapping; review unresolved mappings, configure capacities/print settings and mandatory fields. Save. Download original files, preview them and back up the library.
- To replace a common or auxiliary template, use Configure → Replace for that role. A replacement under the same key archives the previous uploaded file, its configuration and scoped mapping. Revisions → Restore reactivates a previous version and archives the current one. This is upload-revision history, not history of every individual cell-mapping edit.

## New and existing projects
- My projects → New project → keep “Copy active master templates and mappings” checked to inherit independent copies. Existing projects do not change when the master changes.
- For an existing project, Templates & mapping → Copy missing master templates. Only missing keys are copied, never overwriting a project template.
- To install a prepared mapped library backup: My projects → Restore project backup. Open the restored project, Templates & mapping → Publish missing templates to master. This copies template files/configuration, not instrument data; existing master keys are not overwritten. Replace selected existing master roles explicitly if needed.
- Project & inputs → Download blank index, fill your data and Import Instrument Index. You can also import your existing index and use Export / convert current index for a standardized copy. Original tag numbers, custom columns and explicitly unit-labelled source columns are retained; review the exported header/units and ambiguous mappings before using it.
- Multi-tag groups → Auto allocate. Select group by existing document, by type, or single tag according to your needs.
- Templates & mapping → Run automatic mapping. Validate & review → Preview & export. Generate Excel first, inspect the original layout, then enable PDF and combined packages as required.
- Original template Preview shows a simplified worksheet view (first 160 rows / 90 columns); generated preview is separate. Download the original Excel file for exact appearance.

## Validation and limitations
- Permanent project and master storage is PostgreSQL on Render. Local tests use SQLite; a live PostgreSQL/Render environment is not part of this test. Existing V4 project backups remain accepted.
- Template revisions retain previous source bytes in the database and therefore consume storage. Existing projects retain their independent files; use backups and monitor quota. The shared-password app is not a role-based multi-user document-control system.
- A template may contain approved fixed technical values; automatic mapping does not silently overwrite them. Verify fluid, ranges, units, material, document identifiers and revision details against the current project. Master library mappings require approval with your real templates; they are NOT yet delivered preconfigured.
- Existing limits: 35 MB per upload, 15,000 rows per list, 500 allocated tags per generation, 65 MB backup or generated ZIP. Browser preview is simplified. Excel drawing objects, fonts/macros and PDF pagination may not faithfully reproduce every native template.
- Run without cloud DB locally: set APP_USERNAME and APP_PASSWORD (>=16 chars), then python server.py. Existing and V5 test suites: PYTHONPATH=. python tests/test_workflow.py and PYTHONPATH=. python tests/test_v5.py.

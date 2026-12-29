# Instrument Datasheet Generator — Render demo

This separate package is a password-protected, single-workspace demonstration build for Render. It contains the original generation engine, five screens, example data generated at runtime and a Dockerfile. It does NOT include the original private workbook or project files. Do not upload actual project data, proprietary templates, or confidential client information to this demo. Multi-user roles, persistent storage, full tenant isolation, production security review and long-running job support are not provided.

## Upload and deploy
1. Keep your own local copy of this ZIP. Extract it on Windows. Open the extracted folder containing Dockerfile, engine.py, server.py, requirements.txt, README.md and static/.
2. In your private GitHub repository on branch main, use Add file > Upload files. Drag the extracted files AND static folder into the upload area. Do not upload this ZIP itself, the original ZIP, or any engineering workbooks. Commit. Make sure Dockerfile is a file at the same folder level as server.py.
3. In Render, select your existing Web Service, Settings. Branch main, Language Docker, Dockerfile Path ./Dockerfile, Root Directory empty (if files are in repo root), Docker Command empty, plan Free. Set Health Check Path /healthz if desired. If files are inside a subfolder, set Root Directory to that subfolder.
4. In Environment > Environment Variables add APP_USERNAME (choose a username) and APP_PASSWORD (choose a unique password of at least 16 characters), save. Do not put passwords in GitHub, messages, or screenshots. No app access is enabled until both are configured.
5. Manual Deploy > Deploy latest commit. Wait for a successful deploy. Open your assigned onrender.com HTTPS link and sign in using your credentials. Use the built-in demo and select Excel first, then test PDF with small files.
6. Download output ZIP immediately. Free Render storage is ephemeral and may reset on spin-down, redeploy or restart. No persistent project history is guaranteed. PDF rendering can exceed the free instance's memory; working locally remains recommended for actual large projects.

The password gate covers UI and API routes; the health endpoint exposes only service status. It is a basic single-user demo gate, not a production security solution. The user-specified server filesystem output path is disabled. Keep the repository private: previously uploaded sensitive data can remain in Git history even if deleted. If the original ZIP contained sensitive data, contact your organization administrator for history removal and follow your organization's data policies.

## Developer checks
Run with APP_USERNAME and APP_PASSWORD set, and `uvicorn server:app --host 127.0.0.1 --port 10000` for local testing. The Dockerfile uses a non-root Linux user and LibreOffice. The cloud demo was not deployed from this development environment; verify the Render build, browser login, export and PDF memory usage before relying on it.

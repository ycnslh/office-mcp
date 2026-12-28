# office-mcp

Follow `CONTRIBUTING.md` and `SECURITY.md`. In `src/office_mcp/`, keep MCP
registration in `server.py`, typed tool handlers in `tools/` and document logic
in `engines/`. Use the storage abstraction for both local files and OneDrive.
Preserve per-user isolation, path checks and delegated authorization. Follow the
existing `<format>_<action>` naming and structured results for document tools.

## Local checks

From the repository root with Python 3.12 and Poetry 1.8.4, run
`poetry install --with dev`, `poetry run ruff check .` and
`poetry run pytest tests/unit`. Check types with `poetry run mypy src`.
CI runs `poetry run pytest -v --tb=short -p no:cacheprovider` for the full suite.
Use disposable documents and mocked Graph responses. Local DOCX to PDF
conversion needs LibreOffice.

Never commit documents containing personal data, OAuth tokens or environment
files. Obtain explicit approval before using live Graph or MCP services,
deploying or merging to main. See the push exclusions in
`.github/workflows/ci.yml`. Root Markdown and docs/ alone skip the main workflow.
Markdown rules under src/ are application resources and can trigger deployment.
Pull requests still run the checks.

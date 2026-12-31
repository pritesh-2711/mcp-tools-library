# MCP Tools Library

Standalone MCP tools hub for the research assistant application.

The application should connect to this server as an MCP client. New tools can be
added here without coupling their implementation to the main API process.

## Current Tools

- **Document and picture tools**: read, write, change and convert PDF, Word, PowerPoint, text and CSV files, and find
  pictures - see [Document Tools](#document-tools) below.
- `rav_idp_process_and_ingest`, `rav_idp_get_document_fidelity`: RaV-IDP on a local document. Only offered if its
  packages are installed here.
- `analyse`: runs Python/pandas analysis code inside an E2B sandbox.
- **Data tools** (11): `import_file`, `fetch_dataset`, `save_dataset`, `list_datasets`, `read_dataset`, `summarise_dataset`,
  `series_statistics`, `draw_chart`, `create_workbook`, `open_workbook`, `download_workbook` - see
  [Data Tools](#data-tools) below.
- `calculate`: safe mathematical expression evaluator.
- `web_search`: Tavily-backed web search.
- `fetch_webpage`: readable text of a page, PDF or Office file, with the files it links to. Public addresses only.
- **Excel tools** (34 tools across `formatting`, `formulas`, `pivots`, `charts`,
  `macros`, `whatif`, `forecast`, plus read-only profiling primitives) - see
  [Excel Tools](#excel-tools) below.

## Shutdown

The server handles `SIGINT` (Ctrl+C) and `SIGTERM` cleanly — a single Ctrl+C
is enough to stop it. A `try/except KeyboardInterrupt` around `mcp.run()` and
`signal.signal` handlers on both signals ensure the event loop exits on the
first interrupt rather than requiring multiple presses.

## Local Development

```bash
cp .env.example .env
python -m venv .venv
source .venv/bin/activate
pip install -e .
python mcp_server.py
```

For MCP inspector/dev workflows:

```bash
mcp dev mcp_server.py
```

## Configuration

Set these values in `.env` or the process environment:

- `TAVILY_API_KEY`: required for `web_search`.
- `RAV_IDP_PYTHON`: optional; Python of an environment that has the packages of RaV-IDP, for `extract_with_check`.
- `RAV_IDP_MODE`: `full`, `gate_only`, or `no_rav`.
- `RAV_IDP_OUTPUT_DIR`: where RaV-IDP JSON outputs are written.
- `E2B_API_KEY`: required for `analyse`.
- `DATA_STORAGE_ROOT`: where tables are kept. A workspace is removed 14 days after its last use.
- `EXCEL_SOFFICE_BINARY`, `EXCEL_STORAGE_ROOT`, `EXCEL_SESSION_IDLE_TIMEOUT_SECONDS`:
  see [Excel Tools](#excel-tools).

## Document Tools

`server/tools/documents/`. A document is kept in the workspace under its name.

| Tools | What they do |
|---|---|
| `open_document`, `list_documents`, `read_pages`, `find_in_document` | Open a file from the web and read it page by page, with tables. Scans are read with OCR (English and Hindi) |
| `create_document`, `create_presentation`, `edit_document`, `convert_document`, `combine_pdf`, `export_csv` | Write `.docx`, `.pdf`, `.md`, `.txt`, `.pptx` and `.csv` |
| `find_document_pictures`, `find_web_pictures`, `search_pictures`, `crop_picture` | Find pictures; each gets a number such as `p7` |
| `extract_with_check` | A second reading of a PDF with RaV-IDP. Only offered with `RAV_IDP_PYTHON` |
| `import_document`, `document_pages`, `get_picture`, `picture_sheet`, `download_file` | For the application, not for a model |

Needed on the computer: LibreOffice Impress for `.ppt` and for PDFs of slides, **LibreOffice Writer** for `.doc` and for PDFs
that look like the `.docx`, Tesseract with `eng` and `hin` for scans. The Dockerfile installs them. LibreOffice runs with
a profile of its own: no macros, no links, no network, and without the keys of this server.

Requests can have 72 MB, so that uploads up to 50 MB fit in as base64.

## Data Tools

Tables that stay on the server, so that a model passes on a name and not thousands of numbers.

- `fetch_dataset` reads CSV, JSON, Excel and HTML tables from public addresses only (every redirect is checked), up to 40 MB.
- `summarise_dataset`: high, low, first, last, average, sum or count per day, week, month, quarter or year.
- `series_statistics`: growth, growth per year and deepest fall of several series over the same days.
- `draw_chart` returns the chart as data (`line`, `area`, `bar`, `scatter`); the client draws it.
- `create_workbook` writes tables to an Excel file for the Excel tools; `download_workbook` returns it as base64.
- `analyse` finds the tables named in `datasets` as CSV files in its sandbox.

- `import_file` puts an uploaded CSV or Excel file (base64) into a workspace; for the application, not for a model.

Excel files with links to other files, macros, data connections or formulas such as `WEBSERVICE` are read as tables only
and never opened in LibreOffice. The Excel tools refuse formulas that load from other files or addresses.

Every tool takes a `workspace_id`. **The application must set it** and must not leave it to the model: it separates the users.
This server has no sign-in, so keep it on a private address.

Tools run in threads (`server/threads.py`), so one slow tool does not block the others. Excel tools run one after another.

## Excel Tools

Live, in-place Excel/Calc operations - the tool never reads a file, transforms
data elsewhere, and writes a new file; every tool acts on a real, open workbook
via a headless LibreOffice instance, exactly as a human using Excel would.

**System prerequisite (not pip-installable):** LibreOffice Calc plus its Python
UNO bridge must be installed at the OS level - this is what actually drives the
live document, and it isn't a PyPI package (same shape as RaV-IDP's Tesseract
requirement above). On Debian/Ubuntu:

```bash
sudo apt install libreoffice-calc libreoffice-script-provider-python
```

### Tool groups (34 tools, `server/tools/excel/`)

| Module | Tools |
| --- | --- |
| `formatting.py` | number formats, font/fill/borders, alignment, merge, column/row size, freeze panes, formula-driven conditional formatting |
| `formulas.py` | cell formulas, named ranges, sort, autofilter, find & replace, typed value/formula entry |
| `pivots.py` | create/refresh pivot tables |
| `charts.py` | create charts, change chart type |
| `macros.py` | `run_macro_template` - runs one of a fixed, human-reviewed LibreOffice Basic template library by name + typed params. **There is no "source code" parameter anywhere in this module** - an agent cannot submit new macro logic through it, only invoke an existing reviewed template. |
| `whatif.py` | Goal Seek, one/two-variable Data Tables, named Scenarios |
| `forecast.py` | `FORECAST.LINEAR` formulas (live, recalculating) or a numpy-computed moving average (written back as values) |
| `profiling.py` | read-only primitives (`excel_open_workbook`, `excel_list_sheets`, `excel_get_used_range`, `excel_get_range_values`, `excel_list_shapes`) called directly by the backend's ingestion pipeline - not meant for the agent's tool list |

### Design constraints

- **Docstring contract**: every tool's docstring must include `Description:`,
  `Navigation Flow:`, `Keyboard Shortcut:`, and `Args:` sections - enforced at
  import time by `contracts.py::excel_tool`, and re-checked as a CI doc-lint in
  `tests/excel/test_tool_contract.py`.
- **Closed function surface, no code execution**: no Excel tool - including the
  macros module - ever accepts a code/expression/script parameter. This is a
  deliberate contrast with this repo's own `analyse` tool (which *does* run
  agent-supplied Python in a sandbox); Excel tools never do that.
- **Stateless-from-the-caller's-view, stateful internally**: every tool takes
  `workbook_id` as its first argument. `runtime.py` resolves that id to a live
  LibreOffice session via `WorkbookSessionManager` (idle-timeout eviction,
  version checkpoints) entirely inside this server process - callers never hold
  engine state, even though the process does. This is a deliberate, documented
  exception to this codebase's general "MCP tools are stateless" principle.

### Testing

`tests/excel/` runs all 70 tests against a real headless LibreOffice instance
(no mocks) - fixtures are generated once via
`python tests/excel/fixtures/make_fixtures.py`. Install test deps with
`pip install -e ".[dev]"`.

## Data Analysis Tool Design

`analyse` intentionally runs in E2B, not on the host application machine. The
tool accepts a question, Python code, and optional CSV text. The sandbox writes
the CSV into its own filesystem and executes the supplied code there.

This keeps EDA isolated from the app server while still allowing pandas,
matplotlib, scipy, sklearn, and similar packages to be used in the sandbox
environment.

### Chart output

When the Python code calls `plt.show()`, the sandbox captures the rendered plot
as a base64-encoded PNG and returns it in the `charts` key of the tool response.
The application backend validates each image against the PNG magic bytes
(`\x89PNG`) before passing it to the frontend.

**Important:** always use `plt.show()` — never `plt.savefig()`. The sandbox
returns display output only; filesystem writes are not returned to the caller.

Use `plt.figure(figsize=(8, 5))` as the standard figure size to keep chart
dimensions consistent across responses.

## RaV-IDP Notes

The Python module is named `server/tools/rav_idp.py` because hyphenated filenames
are not importable Python modules. The MCP-facing tool names still use `rav_idp`
so callers do not need to care about the implementation filename.

`rav_idp_process_and_ingest` currently processes and persists JSON records in
this repository's output directory. It does not insert into the main application
database yet; that decision can be made after validating the extracted entity
schema and fidelity metrics.

The RaV-IDP package is vendored in this repository under `rav_idp/`; it is not
loaded from a sibling checkout or absolute local path. Install RaV-IDP extras
with:

```bash
pip install -e ".[rav-idp]"
```

RaV-IDP may also require system OCR/layout dependencies from its own repo, such
as Tesseract, depending on the document mode being used.

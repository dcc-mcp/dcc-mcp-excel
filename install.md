# Install DCC Buddy for Excel

<p>
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/assets/dcc-buddy-excel-icon-dark.svg">
    <img src="docs/assets/dcc-buddy-excel-icon.svg" width="32" height="32" alt="" align="middle">
  </picture>
  <code>dcc-mcp-excel</code>
</p>

The adapter is an out-of-process Excel service. It does not install an Office
add-in and it never attaches to a user-owned Excel process. The official
`dcc-mcp-server` owns MCP transport, FileRegistry registration and
heartbeats; this package owns Excel skill packs and workstation generation.

## Requirements

- Python 3.9+ on Windows, macOS or Linux.
- **Headless workbook generation does not require Excel.** Open XML compile,
  read-back verification and structural inspection run anywhere, including on
  a CI runner with no Office installed.
- Desktop Microsoft Excel is required only for the `host_limited` surfaces:
  native formula recalculation, chart and pivot rendering, and PDF export.
- Current `dccmcp` CLI and `dcc-mcp-server` from the same DCC-MCP release.
  The older `dcc-mcp-cli` name remains a compatibility alias.

Confirm the runtime before installing the adapter:

```powershell
dccmcp doctor
dcc-mcp-server --version
```

## Install from PyPI

```bash
pip install "dcc-mcp-excel[headless]"
```

The base package keeps a stdlib-only runtime so it can be installed inside a
DCC that pins its own openpyxl; the `headless` extra adds openpyxl for
workbook compilation.

Verify what this machine can actually do before an Excel run:

```powershell
dcc-mcp-excel preflight
```

`ok=true` means the headless backend is ready. `desktop_excel=false` is
expected on Linux/macOS and on CI: only the `host_limited` capabilities
degrade, and the report lists exactly which ones.

## Source checkout

For adapter development, use an isolated virtual environment:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[dev,sidecar]"
.\.venv\Scripts\dcc-mcp-excel.exe serve
```

## Verification

Registration is not proven by package installation. Start the adapter in a
separate terminal first (`dcc-mcp-excel serve`), then verify the live route in
order, copying the tool slug returned by `search` rather than constructing it:

```powershell
dccmcp doctor
dccmcp list
dccmcp wait-ready --dcc-type excel
dccmcp search --dcc-type excel --query "generate workbook"
dccmcp describe <slug-from-search>
```

If `list` has no Excel row, inspect the adapter process output and the log
paths reported by `dccmcp doctor`. Do not fall back to generic desktop
automation.

## Known limits

- openpyxl writes formulas as text; cached values appear only after Excel
  recalculates the file.
- Charts and pivots declared in the Workbook IR are validated but not
  rendered by the headless writer.
- Pagination, macro execution and VBA are outside the headless surface.

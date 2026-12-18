# DCC Buddy for Excel

<picture>
  <source media="(max-width: 540px) and (prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/excel/icon-dark.svg" width="32" height="32">
  <source media="(max-width: 540px)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/excel/icon-light.svg" width="32" height="32">
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/excel/lockup-dark.svg">
  <img src="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/excel/lockup-light.svg" alt="DCC Buddy for Excel" width="600">
</picture>

Excel adapter for the DCC-MCP ecosystem — the **thin application layer** over
[dcc-mcp-office](https://github.com/dcc-mcp/dcc-mcp-office): structured
workbook generation from production data, headless XLSX compilation and
read-back verification.

**Status: v0.1.3 — headless path live.** The compile pipeline runs end to end
without Excel installed: Workbook IR (`office-ir/1.0`) → headless Open XML
compile (openpyxl) → write-then-read-back verification → structural report.
Skill scripts execute through the dcc-mcp gateway.

Two grades of capability, and the difference is evidence:

| Grade | What it means | Examples |
|---|---|---|
| `verified` | CI-green on a Linux runner, no Office installed | workbook compile, read-back, grid/formula/named-range/validation/conditional-format writes |
| `host_limited` | Requires a separately implemented and verified desktop Excel path | native recalculation, chart and pivot operations, PDF export |

Run `dcc-mcp-excel capabilities` (or the `excel-capabilities` skill) for the
full graded list.

<!-- dcc-mcp-coverage-pointer:start -->
<!-- Generated from dcc-mcp-catalog.yml by scripts/generate_adapter_pointer.py in dcc-mcp/dcc-mcp-core. Do not edit by hand. -->
## Part of the DCC Buddy host matrix

**dcc-mcp-excel** — Excel adapter for DCC Buddy — headless Workbook IR to XLSX compile
with read-back verification over the dcc-mcp-office runtime.

It is one of **49 host adapters** in the DCC Buddy catalog. Every adapter speaks the
same MCP protocol and builds on the same core runtime contract; each one exposes the
tools its own host needs on top of that.

- [All host adapters and install metadata](https://dcc-mcp.github.io/ecosystem)
- [Host matrix on the core README](https://github.com/dcc-mcp/dcc-mcp-core#readme)
- [Showcase](https://dcc-mcp.github.io/showcase)

This block is generated from the catalog entry in
[`dcc-mcp-catalog.yml`](https://github.com/dcc-mcp/dcc-mcp-core/blob/main/dcc-mcp-catalog.yml).
Re-run the generator after changing the catalog.
<!-- dcc-mcp-coverage-pointer:end -->

## Why headless first

The `dcc-mcp-office` shared core already ships a CI-green headless xlsx
writer (`skills/office-generate-production-dashboard`). Building the adapter
on that path means the 1.0 gate — host matrix, preflight self-check,
write-then-read-back — is verifiable in CI on a plain Linux runner instead of
depending on a licensed desktop Office install.

Formula evaluation, chart and pivot operations, and PDF export are declared
`host_limited` and are not verified by the headless path. The current headless
compiler does not write chart or pivot objects from the IR; opening its XLSX
in Excel does not create them. The validation warning suggesting otherwise
should not be treated as proof that a chart was generated.

## Install

<p>
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/excel/icon-dark.svg">
    <img src="https://raw.githubusercontent.com/dcc-mcp/artwork/93d5f7b55ddb6877c1e3857d3e64252e6b17d667/studio/adapters/excel/icon-light.svg" width="32" height="32" alt="" align="middle">
  </picture>
  See the <a href="install.md">installation guide</a> for the out-of-process service. The headless path requires no Excel add-in.
</p>

Install and update the official `dccmcp` CLI first. It is the standard path
for controlling DCC-MCP adapters and skills; `dcc-mcp-cli` remains a
compatibility alias for existing automation.

Linux (x86-64) and macOS:

```bash
curl -fL https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.sh -o install-cli.sh
cat install-cli.sh
sh ./install-cli.sh
```

Windows PowerShell:

```powershell
Invoke-WebRequest https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.ps1 -OutFile .\install-cli.ps1
Get-Content -Raw .\install-cli.ps1
& .\install-cli.ps1
```

The `dccmcp` CLI does not install the live service. To run an Excel adapter,
also install `dcc-mcp-server` from the same DCC-MCP release (see
[install.md](./install.md) to confirm the matching version).

Then install the adapter and enable the headless skill packs:

```bash
pip install "dcc-mcp-excel"
# headless compilation needs the openpyxl extra:
pip install "dcc-mcp-excel[headless]"
dccmcp doctor
```

`wait-ready` and `search` need a running adapter: start `dcc-mcp-excel serve`
in another terminal before using them. See [install.md](./install.md) for the
verified live route and the full step order.

## Skill packs

- `excel-workbook` — compile a Workbook IR into an editable XLSX, then reopen
  it and verify every cell against the source IR; validate an IR; inventory an
  existing workbook.
- `excel-capabilities` — the graded capability report plus the host matrix and
  the start-up preflight self-check.

## Agent usage (via dccmcp / gateway)

1. Start the registered adapter (the launcher binds the bundled skill packs
   and script runtime to the official `dcc-mcp-server`):
   `dcc-mcp-excel serve`
2. Run a skill script directly (gateway `execute_script` contract —
   stdin JSON or CLI flags):
   ```bash
   python src/dcc_mcp_excel/skills/excel-workbook/scripts/generate_workbook.py \
     --input examples/shot_list.json --out out
   ```
3. Validate the packs with the official linter:
   ```bash
   dccmcp lint src/dcc_mcp_excel/skills --warnings-as-errors --non-interactive
   ```

## From production tracking to a spreadsheet

`dcc-mcp-fpt` reads Flow Production Tracking; this adapter turns what it
returns into something you can send. `tests/test_e2e.py` pins that chain with
a real `find_entities` payload: entities → Workbook IR → XLSX → read-back.

## Development

```bash
pip install -e ".[dev]"
pytest
ruff check src tests
```

## License

MIT

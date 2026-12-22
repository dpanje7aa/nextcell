<p align="center">
  <img src="apps/desktop/resources/icon/icon.png" width="128" alt="NextCell icon: a 4×4 grid of cells forming the letter N">
</p>

<h1 align="center">NextCell</h1>

<p align="center">
  Drop in an Excel workbook. Get a live dashboard you can trust, built by your own AI agent.
</p>

<p align="center">
  <img alt="Platform: macOS" src="https://img.shields.io/badge/platform-macOS-0F172A">
  <img alt="Status: prototype" src="https://img.shields.io/badge/status-prototype-3D7BFF">
  <img alt="License: MIT" src="https://img.shields.io/badge/license-MIT-0F172A">
</p>

<p align="center">
  <a href="https://github.com/dpanje7aa/nextcell/releases/latest"><b>Download for macOS</b></a>
  · <a href="#download">install notes</a>
</p>

![A dashboard NextCell built from a 17-sheet valuation workbook](apps/desktop/screenshots/damodaran-light-top.png)

NextCell is a macOS desktop app for people who live in old Excel models. You open a
workbook, and an AI agent running inside the app reads it and builds a dashboard around it:
KPI tiles, tables, charts and input sliders, each bound to real cells. Nothing is copied or
re-typed. Every formula keeps running in a real spreadsheet engine, and every result is
checked against the values saved in the file, so you can see exactly which numbers match
Excel and which do not.

> **Status:** a working prototype. The installers are not signed with an Apple Developer ID
> or notarised, and the app has only been exercised on public test workbooks. Read
> [Known limits](#known-limits) before relying on a number.

## Download

Get the latest installer from the
[releases page](https://github.com/dpanje7aa/nextcell/releases/latest):

| Your Mac | File |
|---|---|
| Apple silicon (M1 or later) | `NextCell-<version>-arm64.dmg` |
| Intel | `NextCell-<version>-x64.dmg` (built, but not yet run on an Intel Mac) |

Because the build is not signed with an Apple Developer ID, macOS blocks a downloaded copy.
Drag NextCell to Applications, then run this once in Terminal:

```sh
xattr -dr com.apple.quarantine /Applications/NextCell.app
```

To let the agent build dashboards you also need the
[Claude Code CLI](https://claude.com/claude-code) installed and logged in. Builds of the
latest commit on `main` are kept for 14 days as the `NextCell-mac` artifact of each
[Build run](https://github.com/dpanje7aa/nextcell/actions/workflows/build.yml?query=branch%3Amain)
(GitHub sign-in required).

## What it does

| | |
|---|---|
| **Builds the dashboard for you** | The agent inspects the workbook, works out which sheets are inputs, calculations and outputs, and composes a dashboard from a fixed set of components. You can drag, resize and edit everything afterwards. |
| **Proves the numbers** | Each formula cell is recomputed and compared with the value saved in the file. The Checks tab lists every mismatch, near-match, unsupported function and unsupported sheet, with its cause. |
| **Keeps the workbook's look** | Sheets open with their own fills, fonts, borders, column widths, merged cells and live conditional formatting. |
| **Edits like a spreadsheet** | A formula bar with coloured references, precedent and dependent tracing, exact undo, and live recalculation across sheets. |
| **Talks about what you point at** | Select tiles, chart series or a cell range and they become context for your next message to the agent. |
| **Builds workbooks from scratch** | The agent can create sheets, write formulas and apply formatting. Its changes arrive as a draft you review and accept in bulk. |
| **Lets you choose the agent** | Claude Code by default, or any agent that speaks the Agent Client Protocol (ACP). Model, effort and skills are selectable per conversation. |
| **Reads macros without running them** | VBA is extracted as text and each procedure is classified. It is never executed. |

<table>
  <tr>
    <td width="50%"><img src="apps/desktop/screenshots/sheet-formatting-damodaran-light.png" alt="A sheet view showing the workbook's own colours and borders"><br><sub>Sheets keep the workbook's formatting.</sub></td>
    <td width="50%"><img src="apps/desktop/screenshots/checks-damodaran-light.png" alt="The Checks tab listing parity results"><br><sub>The Checks tab shows what matches and what does not.</sub></td>
  </tr>
  <tr>
    <td><img src="apps/desktop/screenshots/build-draft-review-light.png" alt="A dialog listing the agent's draft changes for review"><br><sub>Agent edits arrive as a draft you accept or discard.</sub></td>
    <td><img src="apps/desktop/screenshots/selection-chips.png" alt="Selected tiles and a cell range shown as chips above the chat box"><br><sub>Selections become context for the agent.</sub></td>
  </tr>
</table>

## How it works

```mermaid
flowchart LR
  X[".xlsx / .xlsm"] --> R["Independent reader<br/>saved values, formulas, styles"]
  X --> E["IronCalc engine<br/>separate process per workbook"]
  R --> P["Parity check<br/>per formula cell"]
  E --> P
  E --> T["Workbook tools<br/>local MCP server"]
  P --> T
  T <--> A["Your agent<br/>Claude Code or ACP"]
  T --> D["Dashboard spec<br/>JSON, bound to cells"]
  D --> U["NextCell window"]
  E --> U
```

- **The agent never writes UI code and never does arithmetic.** It calls tools that add
  components to a JSON dashboard spec. Components are bound to cells, ranges or names, so
  what you see is always the engine's current value.
- **Two independent readings of the file.** The engine recomputes; a separate reader
  extracts the values the file was saved with. The parity check compares the two.
- **The engine runs out of process.** If it aborts on a malformed file, the app reports the
  error and keeps your other work open.

## Trust model

**Parity.** A formula cell counts as a match only when the recomputed value agrees with the
saved one within 1e-12 relative. Differences up to 1e-9 are reported separately as
near-matches. Measured with `scripts/parity-all.ts`:

| Test set | Formula cells matching |
|---|---|
| Damodaran valuation models (3 workbooks, circular references) | 3,177 of 3,177 (100%) |
| Apache POI test files | 4,692 of 4,894 (95.9%) |
| IronCalc's own test files | 14,237 of 17,604 (80.9%) |

**Agent containment.** With Claude Code, the app launches your own installed, logged-in
`claude` CLI with built-in tools, settings, plugins and skills disabled, so the agent can
only call NextCell's workbook tools. The app never reads or stores your credentials. Agents
connected through ACP keep their own built-in tools, which the app cannot remove; it gives
them no file or terminal access of its own, asks you before each tool use, and shows a
badge saying which case you are in.

**Workbook content is untrusted.** Cell text, sheet names and VBA source are wrapped as
data before they reach the agent, and anything the agent writes on the dashboard is marked
as written by the agent. An agent's change to a cell needs your approval.

## Run from source

Requirements: macOS, Node.js 26, pnpm 12, and the
[Claude Code CLI](https://claude.com/claude-code) installed and logged in if you want the
agent to build dashboards.

```sh
pnpm install          # if pnpm stops on ignored build scripts:
                      #   pnpm install --config.strict-dep-builds=false
cd apps/desktop
pnpm build            # builds the engine package, then the app
pnpm start            # launches NextCell
```

If Electron's binary is missing after install, run `node node_modules/electron/install.js`
inside `apps/desktop`. Then use **Open…** or drop a workbook on the window. Each agent run
is capped at $2 by default. Settings and environment variables are documented in
[apps/desktop/README.md](apps/desktop/README.md).

## Installers

```sh
cd apps/desktop
pnpm package:mac:adhoc   # release/NextCell-<version>-arm64.dmg and -x64.dmg (plus .zip)
pnpm package:dir         # just the .app, quicker, for checking a build
```

[GitHub Actions](.github/workflows/build.yml) does the same on every push and keeps the
installers as a build artifact for 14 days; pushing a tag such as `v0.1.0` publishes them as
a release. The packaged app is then smoke-tested: it must open a workbook with the real engine.

Builds are **not signed with an Apple Developer ID** until these repository secrets are set:
`CSC_LINK` and `CSC_KEY_PASSWORD` (the certificate), and `APPLE_ID`,
`APPLE_APP_SPECIFIC_PASSWORD`, `APPLE_TEAM_ID` (notarisation). Until then macOS blocks a
downloaded copy; to run one anyway, move it to Applications and run
`xattr -dr com.apple.quarantine /Applications/NextCell.app`. The Intel build is produced but
has not been run on an Intel Mac.

## Tests

```sh
pnpm -r typecheck
pnpm -r test                        # engine and app unit tests
cd apps/desktop && pnpm test:e2e    # Playwright + Electron; opens real windows
pnpm --filter @app/calc-core exec tsx scripts/parity-all.ts   # parity on every fixture
```

At the last full run: 386 engine tests, 100 app unit tests, and 41 end-to-end tests passing
with 1 skipped (a live agent run, which spends real money and only runs with `LIVE=1`).

## Known limits

- **Functions.** Of 213 probed, 8 are missing or wrong, including `AGGREGATE` and
  `GETPIVOTDATA`; 49 exist but their values are unverified. See
  [FUNCTION-COVERAGE.md](packages/calc-core/FUNCTION-COVERAGE.md).
- **Engine gaps, all flagged per cell.** The 1904 date system, 3D references
  (`Sheet1:Sheet3!A1`), some legacy array formulas, and named constants.
- **Not shown.** Embedded Excel charts, images, shapes, comments and pivot tables. Dashed
  borders draw solid, rotated text is ignored, and uninstalled fonts fall back.
- **Saving loses some content.** Charts, pictures, comments, data validation, Excel tables,
  print settings and macros are not written back. The save dialog lists what a given file
  would lose, saves a copy by default, and never overwrites a macro workbook.
- **Structure edits.** Inserting or deleting rows and columns, and reordering sheets, are
  not supported.
- **Macros.** VBA is listed and classified but not converted. Cells that call a VBA
  function show as unsupported.
- **Data add-ins.** Bloomberg, FactSet and similar functions are not connected.
- **Large models.** A workbook shows the values Excel saved within a second or two, read-only,
  while the engine loads and verifies it. On synthetic model-shaped workbooks, 464,000 formulas
  became editable in about 3.4 s; 2.9 million formulas (48 MB) took about 22 s and 2.1 GB in
  the engine alone. Electron caps the engine at 4 GB, so beyond roughly 5 million formulas the
  workbook stays read-only. Every edit recalculates the whole workbook (1.2 s at 2.9 million
  formulas).
- **Large lookups.** Each exact `VLOOKUP` over 50,000 rows costs about 50 ms in the engine,
  so sheets with hundreds of them open slowly.
- **Dashboards stay on this Mac.** They are stored in the app's data folder, linked to the
  workbook's path, not inside the `.xlsx`.
- **Unverified.** How saved files look in Excel, and ACP against a real third-party agent.
- **Files.** `.xlsx` and `.xlsm` only; `.xlsb` and `.xls` are refused with a note to re-save.

## Project layout

```
apps/desktop          Electron + React app, agent backends, local MCP tool server
packages/calc-core    Workbook loading, IronCalc adapter, parity check, dependency graph,
                      styles and conditional formats, VBA inventory, Python export, save
fixtures/             Test workbooks: external/ (downloaded) and synthetic/ (generated)
```

Built on [IronCalc](https://github.com/ironcalc/IronCalc), Electron, React,
AG Grid Community, ECharts, CodeMirror and the Model Context Protocol SDK.

## Licence

NextCell's source code is released under the [MIT License](LICENSE).

The workbooks under `fixtures/external/` are third-party test data and are **not** covered
by that licence. Their sources and terms are listed in
[fixtures/SOURCES.md](fixtures/SOURCES.md); the Damodaran spreadsheets in particular carry
no formal licence. Review that folder before making this repository public.

NextCell is an independent project. It is not affiliated with or endorsed by Microsoft or
Anthropic. Excel is a trademark of Microsoft; Claude is a trademark of Anthropic.

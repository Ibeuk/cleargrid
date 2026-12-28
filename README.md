<p align="center">
  <img src="docs/assets/logo.svg" alt="ClearGrid Studio logo" width="420">
</p>

<p align="center">
  <strong>Early Alpha (v0.3.0-alpha)</strong> | Offline-first, <code>#![forbid(unsafe_code)]</code> Rust spreadsheet built for formula auditing and safe editing.
</p>

<p align="center">
  <a href="LICENSE-MIT"><img src="https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/unsafe-forbid-blue.svg" alt="Forbid Unsafe">
  <img src="https://img.shields.io/badge/status-Early%20Alpha-orange.svg" alt="Status">
</p>

<p align="center">
  <img src="docs/assets/demo.gif" alt="ClearGrid Studio live demo: borders, context menu, dynamic array spill, chart resize, and X-Ray debugger" width="960">
</p>

---

ClearGrid is an offline-first spreadsheet engine and desktop app written in Rust with `#![forbid(unsafe_code)]` across the entire workspace. It is built for inspecting, auditing, and safely editing formulas instead of trying to clone every corner of a legacy office suite on day one.

Four things set it apart today:

1. **Risk X-Ray:** On workbook open, it flags circular references, volatile functions, hardcoded constants inside formulas, external/network links, hidden sheets, and cell errors with a scored report.
2. **X-Ray Step Debugger:** Step through nested sub-expressions, `LET`/`LAMBDA`, ranges, and error origins with live Precedents/Dependents SVG arrows and a recalc heatmap.
3. **Git-diffable `.cgrid` + PR-diff review:** Export workbooks to a canonical sorted LF-only `.cgrid` format for real git diffs, and review AI/agent edits in a branch sandbox with atomic `Accept` / `Reject` (single undo frame).
4. **CI-ready `cleargrid-cli` + Excel round-trip:** Run formula and workbook checks headlessly in CI, backed by `100/100` open/save/Excel reopen on our synthetic 100-workbook stress corpus (`92/100` formula value parity, `0` panics).

---

## Architecture

```text
+---------------------------------------------------------------+
|                      ClearGrid Rust Core                      |
|  14 core crates (workspace has 22 crates total):              |
|  engine-core, formula-parser, calc-graph, functions-core,     |
|  xlsx-io, legacy-formats, formatting-print-review, ui-grid,   |
|  settings-engine, analytics-solver, auditing-views,           |
|  tables-charts, i18n-locales, agent-bridge                    |
+------------------------------+--------------------------------+
                               |
          +--------------------+--------------------+
          |                    |                    |
+---------v----------+ +-------v----------+ +-------v----------+
|  cleargrid-studio  | | cleargrid-desktop| |  cleargrid-cli   |
|  Tauri v2 + WebUI  | | egui/glow client | | Headless CI tool |
|  Primary UI        | | Experimental     | | & MCP oracle     |
|  100% offline      | | lighter binary   | |                  |
+--------------------+ +------------------+ +------------------+
```

Five additional Phase 3 crates (`cleargrid-vba`, `cleargrid-etl`, `cleargrid-olap`, `cleargrid-sync`, `cleargrid-plugin-sdk`) exist in the workspace as standalone experimental prototypes with unit tests. They are **not wired** into Studio, Desktop, or CLI yet.

---

## Verified Status (Current Branch)

Every metric below comes from running the repository checks directly:

| Check | Result | Command / Report |
|---|---|---|
| Workspace crates | `22` (`14` core + `3` binaries + `5` unwired Phase 3) | `Cargo.toml` |
| Rust tests (`#[test]`: `173`) | `172 passed, 0 failed, 1 ignored` (`83` targets) | `cargo test --workspace --locked --offline` |
| Built-in function catalog | `505` unique functions | `crates/cleargrid-desktop/src/fn_catalog.rs` |
| Studio i18n key parity | `9/9` locales, `591/591` keys (`missing=0, extra=0`) | `node scripts/check_i18n_parity.mjs` |
| Black-box `EXCEL.EXE` COM parity | `50/50 MATCH, 0 DIFF` | `python scripts/parity_harness/run_parity.py` |
| Dirty `.xlsx` stress corpus (100 books) | `100/100` open/save/Excel reopen, `92/100` formula value parity, `0` panics | [docs/xlsx_corpus_100_report.md](docs/xlsx_corpus_100_report.md) |

The single ignored Rust test is `tests::roundtrip_xlsx_for_excel_com_check`, which `scripts/parity_harness/run_parity.py` invokes directly with `CLEARGRID_RT_IN`/`OUT`.

---

## What Works Today

- **Core calculation engine:** 505 catalog functions, dynamic arrays and spill (`#SPILL!` when blocked), `LET`/`LAMBDA`, `GROUPBY`/`PIVOTBY`, 9 exact Excel error codes, and 1900/1904 date systems.
- **Auditing and safe editing:** Risk X-Ray audit badge, X-Ray step-by-step evaluator, Precedents/Dependents SVG arrows, recalc heatmap, non-linear undo history, `.cgrid` export/import/diff, and Agent PR-Diff drawer (`Accept` / `Reject`).
- **Studio UI (`cleargrid-studio`, primary):** Offline Tauri v2 desktop app (zero external CDN requests), Backstage (`Home`, `Info`, `New`, `Open`, `Save As`, `Export`, `Print`, `Options` with 12 panels), 10 ribbon tabs, 2D row + column virtualized grid, `F2`/`F4` editing, autocomplete, OS clipboard TSV sync, AutoFilter, freeze panes (`#666666` divider), undo/redo, fill-handle series drag, Goal Seek, PivotTable Fields pane, and 8 draggable/resizable SVG chart types.
- **UI Parity Wave 1 styling & formatting:** 19-item Borders menu with shared `.b-edge` edge rendering, 4-tier color palette, live number format previews, selection mini-toolbar, and ECMA-376 `.xlsx` border/style round-trip.
- **File I/O:** `.xlsx` round-trip tested against live `EXCEL.EXE` (`CorruptLoad=0`) for formulas, cached values, built-in `numFmtId` reuse, fonts, fills, 4-edge borders, alignment, comments, data validations, hyperlinks, tables, sheet protection, row heights, rich-text shared strings, conditional formatting, AutoFilter, freeze panes, column widths, array formulas, and multi-series charts. Also supports `.cgrid`, `.csv`, and `.tsv`.
- **Localization:** `en`, `ru`, `uk`, `de`, `fr`, `es`, `ar` (RTL chrome), `ja`, and `zh` at `591/591` key parity.
- **CI and packaging:**
  - [.github/workflows/release.yml](.github/workflows/release.yml): builds `cleargrid-cli`, `cleargrid-desktop`, and `cleargrid-studio` across Windows (`x86_64`), Linux (`x86_64`), and macOS (`aarch64` + `x86_64`) with SHA-256 checksums.
  - [.github/workflows/linux-appimage.yml](.github/workflows/linux-appimage.yml): experimental Linux AppImage build for `cleargrid-studio` with freedesktop `Categories=Office;Spreadsheet;`, `X-AppImage-*` metadata, `.upd_info`, and `.zsync`.

---

## Screenshots (Windows `PrintWindow` Captures)

| Workbook (Light) | Workbook (Dark) |
|---|---|
| ![Workbook Light](docs/screenshots/workbook_light.png) | ![Workbook Dark](docs/screenshots/workbook_dark.png) |

| 4-Edge Outside Borders (`B11:D14`) | Trace Precedents SVG Arrows |
|---|---|
| ![Outside Borders](docs/screenshots/outside_border.png) | ![Trace Precedents](docs/screenshots/s2_trace_precedents.png) |

| Backstage Options (12 Panels) | Russian UI (`ru`) |
|---|---|
| ![Backstage Options](docs/screenshots/backstage_options.png) | ![Russian UI](docs/screenshots/workbook_ru.png) |

| Arabic RTL (`ar`) | Insert Chart |
|---|---|
| ![Arabic RTL](docs/screenshots/options_ar_rtl.png) | ![Insert Chart](docs/screenshots/s2_barchart_no_filter.png) |

---

## Early Alpha Limitations

- **Two frontends, unequal maturity:** `cleargrid-studio` (Tauri v2) is the primary UI. `cleargrid-desktop` (`egui`/`glow`) is an experimental lightweight client sharing the same core engine.
- **Unwired Phase 3 crates:** `cleargrid-vba`, `cleargrid-etl`, `cleargrid-olap`, `cleargrid-sync`, and `cleargrid-plugin-sdk` live in the workspace as standalone experimental stubs. They are not integrated into Studio, Desktop, or CLI, and should not be read as shipped features.
- **Remaining corpus formula diffs (`92/100`):** 8 synthetic workbooks still differ from Excel on values, across 3 root causes:
  - Structured table references `Table[Column]` (5 files)
  - `INDIRECT` / `OFFSET` range and blank-reference edge cases (2 files)
  - `SUBTOTAL(109)` over hidden rows, where Studio drops `hidden_rows`/`hidden_cols`/`merges` on open and round-trip (2 files; 1 overlaps with structured refs)
- **Strict display parity (`66/90`):** Host Excel locale separators and date/time/duration number formats on formula results still differ from ClearGrid's en-US display output.
- **DOM grid ceiling in Studio:** Even with 2D row/column virtualization, aggressive jump-scrolling in WebView2 hits HTML `<table>` reflow limits. Locked 60+ FPS requires moving the grid to `<canvas>`.
- **Monolith files in Studio:** `crates/cleargrid-studio/src/studio_state.rs` (`6,015` lines) and `crates/cleargrid-studio/ui/app.js` (`3,869` lines) need splitting before bigger refactors.
- **Synthetic corpus only so far:** The 100-workbook corpus is clean-room generated. Testing against a real public `.xlsx` corpus is still pending.
- **Arabic RTL grid direction:** Chrome, ribbon, formula bar, sheet tabs, and status bar mirror RTL (`dir="rtl"`). The grid container intentionally stays LTR so column letters, sticky headers, charts, and trace arrows stay aligned.
- **OOXML scope:** Common structures round-trip cleanly, not every ECMA-376 extension (no PivotTable caches, slicers, SmartArt, or macro execution in Studio).
- **Offline sandbox:** `WEBSERVICE` / `IMPORT*` stay disabled offline by design.
- **Linux AppImage:** Experimental CI build; verified on Ubuntu 26.10 / GNOME 51.0 (Wayland) by [@xmha97](https://github.com/xmha97).

---

## Build & Test

```powershell
# Run workspace tests (locked, offline)
cargo test --workspace --locked --offline

# Verify Studio i18n key parity (9 locales)
node scripts/check_i18n_parity.mjs

# Run Excel COM parity harness (requires Excel on Windows)
python scripts/parity_harness/run_parity.py

# Build release binaries
cargo build --release -p cleargrid-cli -p cleargrid-desktop -p cleargrid-studio
```

Release binary sizes are produced in CI by [.github/workflows/release.yml](.github/workflows/release.yml); no prebuilt binaries are checked into this repo.

For reference only, **pre-Wave 1 Windows 11 baseline measurements** recorded:
- `cleargrid-studio`: `27.64 MB` WS host process (`387.01 MB` WS / `248.57 MB` Private total across 7 WebView2 processes); `34.8-40.5 FPS` jump-scroll on `1000x50` DOM grid.
- `cleargrid-desktop`: `87.30 MB` WS / `87.91 MB` Private total RAM.

---

## Good First Issues / Contributing

Good places to jump in right now:

- **Structured table references (`Table[Column]`):** Parse and evaluate ListObject structured references (closes 5 of the 8 remaining corpus diffs).
- **`INDIRECT` / `OFFSET` edge cases:** Fix range evaluation and blank-reference semantics (closes 2 corpus diffs).
- **`SUBTOTAL(109)` and hidden rows/cols/merges:** Stop dropping `hidden_rows`, `hidden_cols`, and `merges` on Studio open/round-trip (closes 2 corpus diffs).
- **`<canvas>` grid renderer in Studio:** Replace the DOM `<table>` grid in `crates/cleargrid-studio/ui/` to clear the WebView2 reflow bottleneck.
- **Real public `.xlsx` corpus:** Add clean, legally redistributable real-world `.xlsx` test files alongside the 100 generated stress workbooks.

See [CONTRIBUTING.md](CONTRIBUTING.md) and [.agents/rules/clean-room-boundary.md](.agents/rules/clean-room-boundary.md).

## Clean-Room Boundary

- Original branding, vector icons (`docs/assets/`, `crates/cleargrid-studio/ui/icons.js`), and clean-room code.
- No copied proprietary source code, trademarks, or third-party office suite assets.

## License

Dual-licensed under either [Apache License, Version 2.0](LICENSE-APACHE) or [MIT license](LICENSE-MIT) at your option.

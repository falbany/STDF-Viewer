# Temperature Handling in the UX — Selection, Split Charts, Full Consistency

Date: 2026-12-08
Status: approved-pending — all 11 user rulings collected, builder check done (3
questions answered, answered points folded in below)
Scope: `deps/temperature.py` (new), `deps/DataInterface.py`, `deps/dut_supersede.py`,
`deps/ChartWidgets.py`, `STDF-Viewer.py`, `deps/ui/stdfViewer_MainWindows.py`,
`deps/SharedSrc.py`, `deps/uic_stdSettings.py`, `deps/uic_stdExporter.py`;
fork-only: `deps/exporter/helpers.py` (re-point), `deps/exporter` charts reuse
Related specs: `2026-11-17-part-id-temperature-format-design.md` (the grammar),
`2026-11-13-wafer-merge-on-remeasure-design.md` + issue #208/#207 (exclusion plumbing)

## Intent and why

STDF has no temperature record that varies per DUT, so multi-temperature data is
encoded in the Part ID (`SN0001_T25.5C`) — the same convention the fork's exporter
already parses (`deps/exporter/helpers.py`). Today the viewer ignores that encoding:
Trend and Histogram mix every temperature into one trace per file, which makes the
charts unreadable and the statistics (mean, Cpk, σ) meaningless — a distribution
spanning −5 °C to 85 °C is not a distribution. The exporter already splits Test
Summary sheets and correlation maps by resolved temperature; the interactive viewer
must catch up so what you see on screen matches what you export.

Goal, as the user stated it:

- Handle multi-file loads whose DUTs carry different temperatures.
- A Part-ID temperature tag takes **priority** over the file's recorded MIR
  `TST_TEMP` (same resolver as the exporter, `resolve_dut_temperature`).
- Display the extracted temperatures in the UX as checkboxes, like the file
  checkboxes.
- Split Trend/Histogram charts by temperature like the existing file split.

Reference file: `IM611B_24-0866-520_GRP-D4_2025-11-07_13-44-04.std` — 47 DUTs
interleaving `SN0541_T25C`, `SN0541_T-5C`, `SN0541_T85C`, …, `MIR TST_TEMP` empty.

## Goals

1. **Shared temperature module** (`deps/temperature.py`, new file, upstream-safe):
   the exporter's grammar moves/ports here — `TEMPERATURE_RE` (+ `PART_ID_SEPARATOR`,
   the loose unit grammar, Kelvin→°C at 2 dp), `parse_temperature`,
   `parse_temperature_text` (MIR free text incl. `#1 → 25C` composite cells),
   `resolve_dut_temperature` (Part-ID tag wins, file `TST_TEMP` fallback),
   `format_temperature_label` (`25.0` → `"25"`), `part_id_base`. One compile at
   import; no per-call regex compilation. On the fork, `deps/exporter/helpers.py`
   re-exports from this module so viewer and exporter can never diverge.
2. **Temperature Selection group box** in the left panel, directly under File
   Selection, behaving exactly like it: rebuilt at load, one checkbox per
   discovered temperature (`T-5°C`, `T25°C`, `T85°C`, and `T?` when any DUT has no
   resolvable temperature), all checked by default, sorted ascending numerically
   with `T?` last, DUT count on hover, hidden when ≤ 1 group exists (single-temp
   sessions stay byte-identical to today). Discovery happens once per load over all
   DUTs (like `availableSites`), independent of later exclusion changes.
3. **Trend & Histogram split by (file, temperature)**: when ≥ 2 temperature groups
   resolve, the plot unit becomes the `(fid, temp)` pair — a flat sequence of
   panels in the same arrangement rules as today's file split (Trend: horizontal
   row, left axis on first plot, y-linked; Histo: vertical stack or horizontal
   bars per `vert_bar`, value-linked). Panel label `File {fid} - T25°C` (or
   `File {fid}` when the temp group is `T?`). Site colors and file symbols
   unchanged inside a panel. Stats (min/max/mean/median/σ/Cpk), dynamic limits,
   y-axis range and histogram binning are recomputed **per temperature group** —
   that is the point.
4. **Trend X axis within a temperature panel**: re-ranked sequential `0..N-1`
   (dense traces; per-file panels already restart their indices, so this matches
   precedent). The **real** `DUTIndex` stays in the hover tooltip and drives
   rubber-band pick-mode → DUT table selection (the view needs a rank→DUTIndex
   mapping set at draw time; `WaferViewBox` is unaffected — wafer plots keep real
   coordinates).
5. **Full consistency contract** (the #208/#209 contract, now for temperature):
   unchecking a temperature drops those DUTs from **every** view, through the one
   `dut_exclusion` pipeline — File Info DUT counts, Test Data table, DUT Summary
   table, Test Statistics, Trend/Histogram, Bin Summary. Composable with Latest
   Only / Keep-All (a DUT dropped by either filter is gone).
6. **Table splits** (same trigger as the charts: ≥ 2 temperature groups resolve;
   the checked set then filters content everywhere):
   - Test Statistics: rows split per (file, temperature) — the row label gains a
     `/ T25°C` segment after the site segment; Fail Num / Cpk / Average / Median /
     St. Dev. / Min / Max become per-temperature; low-Cpk fail markers evaluate
     per temperature.
   - Bin Summary table: rows split per (file, temperature) so per-temperature
     yields are visible directly in the Bin tab.
   - DUT Summary table: a new **Temperature** column (numeric °C, exporter's
     resolver), sortable, shown only when ≥ 2 groups resolve (hidden like
     WaferID/XYCOORD), plus sortable numeric handling in `DutSortFilter.lessThan`.
   - Bin **charts** and Wafer/Stacked Map: filtered-only (no extra panels) —
     checked temperatures just drop DUTs from the existing per-file panels/maps.
7. **Latest Only becomes temperature-scoped**: supersede keys gain the resolved
   temperature — `(temp, WAFER_ID, PART_ID)` by default, `(temp, WAFER_ID, X, Y)`
   under Match Wafer XY. An 85 °C run never supersedes a 25 °C run of the same
   device/die. `DutRecord` gains a `temperature` field resolved in
   `build_dut_records` (needs per-fid file temperatures passed in). Identical
   behavior when no temps resolve (all-`None` temp participates as one bucket).
8. **Configurable Part-ID regex**: new General setting
   `part_id_temp_regex` (default `""` = built-in grammar). When non-empty it
   replaces the built-in `TEMPERATURE_RE` for Part-ID parsing; it must provide a
   `temp` named group and may provide `unit` (same contract as the built-in
   pattern; Kelvin conversion still applies when `unit` matches K). An
   un-compilable or contract-violating custom pattern is ignored (falls back to
   built-in, one-time warning). `TST_TEMP` free-text parsing stays built-in.
   Settings UI: a line edit + documenting tooltip in the General page
   (`uic_stdSettings`), invalidating the compiled-pattern cache on change.
   **Applies live**: a regex change re-resolves every DUT's temperature, re-runs
   discovery, rebuilds the Temperature Selection checkboxes and refreshes all
   views (same applySettings → refresh plumbing other settings use; the
   re-resolution is one pass over DUT records).
9. **Export dialog** (`uic_stdExporter`): the same Temperature Selection group
   box (seeded from the viewer's checked temperatures via the existing channel
   round-trips, like file checkboxes), with **filter-only parity**: unchecked
   temperatures drop DUTs from everything the export produces — chart images,
   Test Summary / DUT Summary data, Wafer / Stacked Wafer / Bin sheets,
   correlation maps — through the same exclusion pipeline the viewer uses. The
   exporter's existing `split_temperature` setting keeps owning Test Summary
   sheet/row structure (no new per-(file, temp) row logic in the worksheet
   writers in v1).
10. **Upstream-first packaging**: the upstream PR carries `deps/temperature.py`
    + the viewer edits only; every exporter reference stays fork-side. This is
    upstreamable core work like #208/#209 (new file + contained core edits; no
    schema changes — temperature is resolved in Python from `PART_ID` + the
    File_Info `Test Temperature` rows already fetched by `getFileInfo()`).

## Non-goals

- No per-temperature Bin-chart panels or Wafer-map panels in v1.
- No temperature editing / manual override UI; no per-DUT temperature table edit.
- No persistence of the checked temperatures across sessions (session state,
  like file/site checkboxes).
- No DB schema changes; no re-fetch per temperature (grouping happens in memory
  over already-fetched DUT data / `DutRecord`s).
- PPQQ tab untouched in v1 (keeps whole-population per-file rendering; it must
  simply keep working — the split data path is opt-in per call).
- No configurable separator setting (`PART_ID_SEPARATOR` stays a code constant,
  per the 2026-11-17 grammar spec).

## Anti-goals (failure modes to design out)

- **False positives**: a Part ID like `SN541_T255X` must NOT read as 25° — the
  built-in grammar's unit/lookahead rules stay intact (custom regexes are the
  user's own responsibility).
- **Supersede regressions**: temperature-scoped keys must not change behavior
  for single-temperature or untagged files (all-`None` must behave exactly like
  today's keying).
- **Divergent views**: no view may compute temperature with a different resolver
  or a different exclusion set — one resolver, one exclusion map, everywhere.
- **Crash on bad regex**: an invalid custom pattern must degrade to built-in,
  never raise during load.

## Constraints

- Fork must keep pulling upstream cleanly: upstream-facing diff = new
  `deps/temperature.py` + tight edits in existing core files (same shape as
  #208/#209); fork-only files (`deps/exporter/*`) are never part of an upstream PR.
- Exclusion cache keys must include the checked-temperature set (and the regex
  setting) so stale exclusions can't survive a checkbox change.
- When ≤ 1 temperature group resolves: no new group box, no table splits, no
  data-shape change — byte-identical output everywhere (the regression gate for
  the whole suite).
- Performance: temperature resolution is one pass over DUT records; per-panel
  re-stats reuse the existing `getTestDataFromHeadSite` + `apply_dut_exclusion`
  machinery per (fid, temp) — no new fetches.

## Decided by the user (2026-12-08)

1. Flat sequence of (file, temperature) panels (not a grid, not temp-only plots).
2. Trend X re-ranked sequential, real DUTIndex in tooltip/selection.
3. Unresolvable DUTs form their own `T?` group **with** a checkbox.
4. Full consistency contract — all views honor the filter.
5. Test Statistics **and** Bin Summary rows split per (file, temp); DUT Summary
   gains a Temperature column; bin charts & wafer map filtered-only.
6. Latest Only scoped per temperature.
7. Built-in grammar default **plus** configurable Part-ID regex in Settings.
8. Export dialog gets Temperature Selection too.
9. Custom regex applies live (re-resolve + re-discover + re-render immediately).
10. Export parity is filter-only; `split_temperature` keeps owning sheet/row
    structure in exports.
11. Merge-group `TST_TEMP` collapse accepted and documented (no warning in v1).

## Known limitations

- **Merge groups with differing per-subfile `TST_TEMP`**: for a multi-SubFid
  `Fid` the File_Info "Test Temperature" cell is the composite
  `"#1 → 25C\n#2 → -40C"`; `parse_temperature_text` takes the first subfile's
  value, and `Dut_Info` has no SubFid column — so **every untagged DUT** of that
  group resolves to subfile #1's temperature. Accepted (the exporter behaves
  identically today, so screen == export); Part-ID tags remain the escape hatch.
  No warning in v1.

## Calls I made (check while reading)

- Group label rendering: resolved temps render via `format_temperature_label`
  + `°C` (`T25°C`, `T-5°C`, `T85.5°C`); the unresolved group is literally `T?`.
- The Temperature Selection group box appears only when ≥ 2 **groups** resolve
  (T? counts as a group); with exactly one group everything collapses to today.
- Global grouping: temperatures are discovered across all loaded files and merged
  into one checkbox set (two files both testing T25 share the `T25°C` checkbox).
- Kelvin tags normalize into the same °C value space (298 K joins 24.85 °C),
  consistent with the exporter's sheet naming.
- Custom-regex contract: full-pattern replacement of `TEMPERATURE_RE` requiring a
  `temp` named group (optional `unit`); it does not touch `TST_TEMP` parsing.
- **Supersede keys keep the raw `PART_ID`** (temp prepended to the key, no
  `part_id_base` normalization inside keys): `SN001_T25C` and `SN001_T25.0C`
  keep superseding each other exactly as today in single-temperature sessions —
  normalizing would be a behavior change, violating the anti-goal above.
- DUT Summary Temperature column shows the raw numeric °C (blank when
  unresolved), matching the exporter's Temperature metadata row semantics.
- File Info tab itself is metadata (not DUT-scoped) and stays as-is.
- The fork's `deps/exporter/helpers.py` becomes a re-export shim over
  `deps/temperature.py` (names unchanged, so the exporter suite keeps passing).
- Upstream issue text describes the feature standalone (Part-ID convention +
  `TST_TEMP` fallback) without referencing the fork's exporter.

## What's left to the builder

- Exact data-shape choice for the split path (e.g. `Data` keyed by `(fid, temp)`
  tuples vs nested dicts) and the `select_temps` parameter contract on
  `getTrendChartData` / `getTestStatistics` / `getBinStatistics` (None = legacy
  shape, so PPQQ and every non-split caller keep working).
- The `TrendViewBox` rank→DUTIndex plumbing (where the mapping lives, how
  `getSelectedDataForDutTable` translates).
- Reuse `CHECKBOX_PER_ROW`/height-management mechanics between the File and
  Temperature group boxes (probably extract a small shared helper).
- Where per-fid file temperatures are cached in `DataInterface` (one
  `getFileInfo()["Test Temperature"]` read at load).
- Test plan: unit tests for `deps/temperature.py` (grammar matrix ported from
  `tests/exporter/test_helpers.py`), grouping/resolver edges (Kelvin merge, `T?`,
  composite TST_TEMP), latest-only per-temp keys, exclusion-cache invalidation,
  plus GUI tests in the `test_latest_only_ui.py` style (toggle across views,
  single-temp regression, export dialog seeding).

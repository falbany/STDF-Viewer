# NG Milestone 1 — Layout & Ownership Split ("quarantine light") + Dockable Workspace

Status: PROPOSED · Target branch: `ng/milestone-1-layout` → NG `main` · Baseline: fork `dev` (9923a07, 1051 tests green)

GitHub milestone: [Milestone 1 — NG foundation & layout](https://github.com/falbany/STDF-Viewer-NG/milestone/1)

Tracked issues (scope added 2026-12-14, adapted from unanswered upstream proposals
[noonchen#215](https://github.com/noonchen/STDF-Viewer/issues/215) /
[noonchen#216](https://github.com/noonchen/STDF-Viewer/issues/216)):

- [NG#1](https://github.com/falbany/STDF-Viewer-NG/issues/1) — Dockable workspace
  phase 1: sidebar + Test Statistics as floating/dockable panels
- [NG#2](https://github.com/falbany/STDF-Viewer-NG/issues/2) — Dockable workspace
  phase 2: every data view a dockable panel, several visible at once
- [NG#3](https://github.com/falbany/STDF-Viewer-NG/issues/3) — CI/CD workflows:
  tests + lint gates on PRs, release automation (expands W4)

Sequencing note: W1–W5 (layout split) land **first** — the dock refactor touches
`deps/` GUI files (`STDF-Viewer.py`, `deps/uic_std*`), and doing it before the
ownership freeze would muddy the W1 manifest and the upstream-sync baseline. NG#1
then NG#2 follow on top of the frozen layout.

## Goal

Make STDF-Viewer-NG a two-zone repository so that upstream maintenance (noonchen's
bugfixes, if he ever returns) and NG feature work never touch the same files:

- **Upstream zone** — noonchen's viewer code. Paths are **never renamed** and never
  edited, except to port an upstream commit. Upstream diffs therefore apply cleanly
  forever.
- **NG zone** — everything this project adds (exporter, viewer extensions, tests,
  docs, and future `packaging/` + `web/`). Free to restructure at will.

## Decision record

Three layouts were considered:

1. **Ownership-only** (status quo: rely on lint scoping + CODEOWNERS). Rejected:
   zero mechanical protection, ownership stays implicit.
2. **Full physical quarantine** (move viewer into `upstream/`, new package names).
   Rejected: renaming upstream paths churns every upstream file → future upstream
   syncs conflict forever, defeating the purpose.
3. **Quarantine light** (chosen): keep all upstream paths exactly as they are
   (`deps/DataInterface.py`, `uic_*.py`, `cystdf/`, `rust_stdf_helper/`,
   `STDF-Viewer.py`, `build_tools/`, `fonts/`, …) and **move the NG-owned code out
   of `deps/` to the repository top level**. Two upstream files keep their existing
   hook imports updated (a 2-line edit each, both already carrying fork hooks).

## Target layout

```
STDF-Viewer-NG/
├── STDF-Viewer.py            # upstream — entry point (unchanged path)
├── deps/                     # UPSTREAM ZONE (unchanged paths)
│   ├── DataInterface.py      #   … + 2 hook-import lines updated
│   ├── uic_stdExporter.py    #   … + hook-import lines updated
│   ├── DatabaseFetcherRust.py#   … + 1 hook-import line updated
│   ├── ui/ cystdf/ rust_stdf_helper/ …   (all upstream)
├── exporter/                 # NG — moved from deps/exporter/ (git mv)
├── viewer_extensions/        # NG — moved from deps/ (git mv)
│   ├── temperature.py        #     issue #30 grammar
│   └── dut_supersede.py      #     issues #207/#208
├── tests/                    # NG (imports updated to new paths)
├── docs/ng/                  # NG specs & milestones (this file)
├── perf/                     # NG
├── packaging/                # NG — Milestone 2 (Briefcase)
├── web/                      # NG — Milestone 3 (FastAPI)
├── pyproject.toml            # NG — name, lint scopes updated
└── (fonts/, screenshots/, build_tools/, LICENSE, README… — mixed/upstream, unchanged)
```

## Work items

### W1 — Ownership manifest
- Generate `docs/ng/OWNERSHIP.md`: the authoritative list of upstream-owned paths.
  Mechanical source: `git diff --name-status upstream/main dev` → `M` = upstream file
  carrying NG hooks (hook sites re-flagged with `# fork(falbany):` comments — already
  the convention), `A` = NG-owned, everything else untouched = upstream.
- Rule going forward: NG features may **add** files only in the NG zone; edits inside
  the upstream zone are limited to porting upstream commits.

### W2 — Move `deps/exporter/` → `exporter/` (git mv, history preserved)
Import/contact points to update (all verified to exist at baseline):
- `deps/uic_stdExporter.py`: `from .exporter.dedup import compute_fid_ranks` →
  `from exporter.dedup import …` (other call sites use the injected generator/contract
  objects — verify with grep `\.exporter`).
- `deps/DatabaseFetcherRust.py`: `from deps.exporter.dedup import file_dates_from_rows`
  → `from exporter.dedup import …`.
- Inside `exporter/`: grep for `deps.exporter` in docstrings/comments (contract.py,
  overview.py, generator.py, worksheets/*) and in any absolute imports — rewrite to
  the new path; the `contract.py` ReportHost docstring-coupling note is updated as part
  of this (queued item from the AGENTS.md review).
- `tests/exporter/*`: all `from deps.exporter.…` → `from exporter.…`.
- `pyproject.toml`: `[tool.ruff] include` `deps/exporter/**/*.py` → `exporter/**/*.py`;
  `[tool.pyright] include` likewise; pylint excludes unchanged otherwise.
- `[tool.uv.sources] rust_stdf_helper = ./deps/rust_stdf_helper` — **unchanged**
  (stays in the upstream zone).
- Perf scripts / docs referencing `deps/exporter` paths (docs/, perf/, AGENTS.md in
  exporter/) — path updates only, no semantic edits.

### W3 — Move `deps/temperature.py` + `deps/dut_supersede.py` → `viewer_extensions/`
- `deps/DataInterface.py` updates the two hook import blocks
  (`from deps.dut_supersede import …`, `from deps.temperature import …`) →
  `from viewer_extensions.…`; `# fork(falbany):` markers preserved.
- Grep `deps.temperature|deps.dut_supersede` across tests + exporter (exporter has a
  temperature shim module) and update.
- Check `viewer_extensions/` needs `__init__.py` (deps/ had one at top level).

### W4 — CI & rebrand-lite
- `build.yml`: keep the packaging matrix (paths unchanged, it still builds
  `STDF-Viewer.py`); remove/replace badges that point at noonchen's repo from the NG
  README (already credited section exists).
- Add a **test job** to CI: `uv sync --dev`, `uv run pytest -q`, then the three gates
  (`ruff check`, `pylint`, `pyright`) with the existing exit-zero-tolerances the fork
  uses — this is the first CI enforcement ever, and it is cheap because uv + cache are
  already set up.
- `pyproject.toml` `name = "STDF-Viewer-NG"` (import paths are unaffected — the app
  has no installable package yet; revisit at Milestone 2).

### W5 — Acceptance & release
- Full suite green (≥ 1051 tests), three lint gates clean on the new paths.
- Grep gate: zero references to `deps.exporter` / `deps.temperature` /
  `deps.dut_supersede` anywhere.
- Upstream-sync dry run: `git merge --no-commit upstream/main` on a scratch branch —
  expected conflict surface = the same hook-carrying upstream files as today
  (DataInterface, uic_stdExporter, DatabaseFetcherRust, uic_std* GUI pages), **plus
  nothing new**; abort the merge afterwards.
- Merge to NG `main`, tag **`v4.1.0-ng.1`**, enable branch protection on `main`.

## Risks & mitigations

| Risk | Mitigation |
|---|---|
| Import churn breaks runtime GUI code not covered by tests | Grep-driven update list (W2/W3 are exhaustive, ~30 files); manual `showUI` smoke test before merge |
| Upstream sync now conflicts in moved paths | No — upstream never referenced `deps/exporter` (it didn't exist there); W5 dry-run proves it |
| `git mv` obscures blame/history | `git log --follow` works; moves are one commit, imports another — easy bisect |
| CI packaging job breaks | `STDF-Viewer.py` and `deps/` entry paths untouched; matrix runs unchanged |

## Out of scope (later milestones)
- M2: Briefcase packaging ([NG#4](https://github.com/falbany/STDF-Viewer-NG/issues/4),
  milestone "Milestone 2") — depends on this layout: packages at top level.
- M3: FastAPI export service (`web/`).
- PySide6 migration: parked brainstorm; layout change is neutral to it.

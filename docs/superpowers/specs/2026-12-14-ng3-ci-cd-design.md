# NG#3 — Automatic checks and tag-triggered releases — Design

Status: DRAFT, waiting for approval · Written 2026-12-14, revised after review and after
comparing with the maintainer's ProFiles project, same day. One point is still open (C9).
Issue: [falbany/STDF-Viewer-NG#3](https://github.com/falbany/STDF-Viewer-NG/issues/3) · Milestone 1
Baseline: fork `dev` = NG `main` at `cbce736` (1051 tests green locally)

## 1. Intent

STDF-Viewer-NG was published on 2026-12-14 from the fork's `dev` branch. The only workflow it
inherits is upstream's packaging build. That build never runs a test or a lint check, and
nothing stops a broken change from landing on `main`.

This work adds two things:

1. **Checks.** Every change reaches NG's `main` through a pull request, and `main` only
   accepts it after automatic checks pass.
2. **Releases.** Pushing a tag that starts with `v` builds the four installers the way they are
   built today, and prepares a GitHub Release with those files attached.

When this work is finished, NG's page shows green checks and **no release**. People keep running
the app with uv. The first real release is one tag away, whenever the maintainer decides.

Where the maintainer's other project, [ProFiles](https://github.com/falbany/ProFiles), already
has a good habit, this design follows it. Section 10 lists what was taken and what was kept
different on purpose.

## 2. Goals, non-goals, anti-goals

### Goals

| # | Goal |
|---|------|
| G1 | A pull request into `main` gets one required check: the full test suite with a coverage floor, plus the three lint commands. It passes or fails without human effort. |
| G2 | `main` refuses direct pushes. A pull request plus a passing check is the only way in. |
| G3 | A `v…` tag runs the checks, builds the four installers with today's recipe, and prepares a GitHub Release with four files named by version and platform, plus a checksum file. |
| G4 | The release machinery is proven once on a throwaway version. The draft release, the tag and the scratch branch are deleted afterwards. |
| G5 | The app's "Check For Updates" button looks at NG's releases, not upstream's. |
| G6 | A short written procedure exists for making a release. |
| G7 | The same checks can be run on the maintainer's machine with one command before opening a pull request. |

### Non-goals

- Publishing a real release. That is a separate decision.
- Briefcase, code signing, notarization, an MSI or `.app` store package ([NG#4](https://github.com/falbany/STDF-Viewer-NG/issues/4)).
- A lock file. `uv.lock` is ignored on purpose upstream; this work leaves that alone.
- A `ruff format` gate. Nine files would have to be reformatted first (F13). Follow-up.
- Pre-release tags (`v4.2.0-rc.1`). The app cannot read them (F7).
- Linting or typing upstream's code beyond the current scope (`deps/exporter`).
- Auto-publishing releases, unless C9's open point is decided that way.
- Pre-commit hooks, issue templates, pull request template, CODEOWNERS.
- Changes to what the installers contain or how they are installed.
- Any application code change other than the one in C18.

### Anti-goals (a failure even if everything "works")

- A release of any kind becomes visible to the public as a side effect of this work.
- A pull request is blocked by a check that failed for a reason unrelated to the change
  (no free Mac arm machine, a docs-only path filter).
- Fork `dev` and NG `main` drift apart, so the next pull request shows old commits or conflicts.
- An installer that cannot start, or that lacks NG's own modules, gets attached to a release.
- The installers come out different from today's in content or recipe.
- A user-visible message that is untrue, for example "Cannot connect to Github" when the real
  situation is that no release has been published yet.
- The check on the maintainer's machine and the check in CI are two different sets of commands,
  so a change passes one and fails the other.

## 3. Facts the design rests on

All verified on 2026-12-14 unless noted.

- **F1 — today's build** (`.github/workflows/build.yml`): matrix `windows-2022`, `ubuntu-22.04`,
  `macos-15` (arm64), `macos-15-intel`. It builds a NumPy wheel without BLAS from source and
  caches it per image. `uv sync --dev` builds the Rust helper through maturin; the workflow never
  installs Rust, so the runner images provide it. PyInstaller freezes with one `.spec` per
  platform under `build_tools/`. Outputs: `build_tools/STDF-Viewer-macos.dmg` (both Mac legs
  write the **same file name**), `build_tools/STDF-Viewer-emptyDEB.deb`,
  `STDF_Viewer_win.zip` (holds `dist/STDF-Viewer/`). Each leg uploads one artifact named
  `STDF_Viewer_<matrix.os>`. `fail-fast: true` is set. Triggers today: push to `main`,
  pull request into `main`, weekly schedule, manual.
- **F2 — Mac arm machines are scarce.** In all four runs NG has had, the `macos-15` leg was
  cancelled after 15 to 18 minutes without ever getting a machine. **No Mac arm installer has
  been built on NG yet.** Upstream's scheduled run of 2026-12-13 (about 03:00 UTC on a Sunday)
  succeeded on all four legs, so the leg works when a machine is free.
- **F3 — durations with warm caches:** Linux 3 to 4 min, Windows about 4 min, Mac intel 6 to 8 min.
  "Install dependencies" is 1.6 min on Linux including the Rust build. The custom NumPy build
  costs 3 to 5 min on a cache miss.
- **F4 — tests and gates.** 1051 tests pass locally in 13 s. The Qt tests set
  `QT_QPA_PLATFORM=offscreen` themselves. The gates, as run on the maintainer's machine:
  `uv run ruff check deps/exporter`, `uv run pylint deps/exporter` (10.00/10), `uv run pyright`
  (0 errors). `pyproject.toml` scopes ruff, pylint and pyright to `deps/exporter`.
- **F5 — today's Windows installer already carries NG's code.** Listing the modules inside
  `STDF-Viewer.exe` shows all 23 `deps.exporter` modules, `deps.temperature`,
  `deps.dut_supersede`, `xlsxwriter`, `PIL`, `numpy`, `pyqtgraph`, `rust_stdf_helper`, and no
  dev tool (pytest, ruff, pylint, pyright, openpyxl). The app has no dynamic imports.
- **F6 — the version lives in three places.** `pyproject.toml` `version = "4.1.0"`;
  `STDF-Viewer.py` line 80 `Version = "V4.1.0"`; `build_tools/STDF-Viewer-emptyDEB/DEBIAN/control`
  `Version: 4.0.0` (stale).
- **F7 — the app's update check.** It runs only when the user clicks "Check For Updates" in the
  About box (`onAbout`, about line 580). It never runs at startup. `checkNewVersion` (about line
  346) calls `https://api.github.com/repos/noonchen/STDF-Viewer/releases/latest`, turns the tag
  into numbers with `lstrip("vV").split(".")`, and shows "<tag> is available!" if the latest is
  newer, otherwise "You're using the latest version." Any failure, including an HTTP 404 or a tag
  it cannot parse, ends in the `except` block, which shows a "Cannot connect to Github" dialog
  with the error text. GitHub's `releases/latest` ignores drafts and pre-releases, and answers
  404 while a repository has no release.
- **F8 — required checks plus path filters do not mix.** A workflow skipped by a path filter
  reports no status, and a required check that never reports blocks the merge forever. A check
  that is not required may be path-filtered without harm.
- **F9 — upstream's release convention.** Tag `V4.0.0` (2022), files
  `STDF-Viewer-V4.0.0-64bit-macOS-intel.dmg`, `STDF-Viewer-V4.0.0-64bit-ubuntu.deb`,
  `STDF-Viewer-V4.0.0-64bit-win10.zip`.
- **F10 — remotes.** `origin` is the fork (`falbany/STDF-Viewer`), `ng` is
  `falbany/STDF-Viewer-NG`. Fork `dev`, `origin/dev` and NG `main` are identical at `cbce736`.
- **F11 — no lock file is tracked.** Every CI run resolves dependencies afresh. (The tracked
  `requirements.txt` is a compiled list for the README's manual install; no workflow reads it.)
- **F12 — NG's current settings.** No branch protection. Squash, rebase and merge commits are
  all allowed. Workflows get a read-only token by default.
- **F13 — formatting is not uniform.** `uv run ruff format --check deps/exporter tests` reports
  that 9 of 23 files would be reformatted.
- **F14 — exporter coverage is 97 %.** Running the whole suite with
  `pytest --cov=deps/exporter` covers 2,976 statements and misses 79, in 18 s. `pytest-cov` is
  not in the dev group today.

## 4. Decisions

### 4.1 Decided by the maintainer

- **D1** People who want the latest run the app with uv. Installers come with releases.
- **D2** A release builds the installers as today and attaches them.
- **D3** A change reaches NG's `main` only through a pull request, after the checks pass.
- **D4** A `v*` tag is what starts a release.
- **D5** This work ends "ready, not released": machinery proven on a throwaway draft, no public
  release.

### 4.2 Calls made by the author of this document (overrule any of them)

**Checks**

- **C1 — one required check job, Linux only, named like ProFiles.** Job `quality`, displayed as
  "Quality gates", on `ubuntu-22.04`, the same image the Linux installer is built on, with
  named steps. Steps: `uv sync --dev` (plain NumPy from PyPI, not the custom no-BLAS build);
  `uv run pytest --cov=deps/exporter --cov-fail-under=95`; `uv run ruff check deps/exporter`;
  `uv run pylint deps/exporter --fail-under=10.0`; `uv run pyright`. The pylint floor is the
  project's standing rule with ProFiles's mechanism; the coverage floor sits just under
  today's 97 % (F14). `pytest-cov` joins the dev group. The coverage flags are given on the
  command line in CI and in `make test`, not in `pyproject.toml`, so running one test file
  still works. Expected duration about 3 to 4 minutes; confirm on the first run.
- **C2 — triggers.** `pull_request` (any pull request, no path filter, see F8) and `push` to
  `main` and `dev`. The same file serves NG (target `main`) and the fork (target `dev`).
- **C3 — superseded runs are cancelled.** A new push to a pull request branch cancels that
  branch's running check, as in ProFiles. Never on tags.
- **C4 — when the installers are built.** After a merge to `main` (a docs-only push is skipped),
  by the weekly schedule, by hand, and by a tag. **In addition, a packaging dry run on pull
  requests**, as ProFiles does for its Windows installer: the Linux leg alone, only when the
  pull request touches `pyproject.toml`, `STDF-Viewer.py`, `deps/`, `build_tools/` or
  `build.yml`, and never a required check (F8). The other three legs stay off pull requests,
  because of F2.

**Protection of `main`**

- **C5 — settings.** Required status check: "Quality gates". Pull requests required, zero
  approvals. Branch need not be up to date with `main` to merge. Only merge commits are
  allowed: squash and rebase merging are switched off in the repository (F12), because F10's
  "identical histories" only survives merge commits. Administrators are not exempt. Force pushes
  and deletion stay off.
- **C6 — switched on last.** Protection is turned on only after "Quality gates" has passed once
  on `main` itself.

**Releases**

- **C7 — tag shape `vX.Y.Z`**, lower-case `v`, three numbers. It matches the `v*` trigger and is
  the shape the app can read (F7). Checked by a `guard` job that runs first, as in ProFiles.
- **C8 — the tag must agree with the code.** The `guard` job fails, before anything is built, if
  the tag's three numbers differ from the version in `pyproject.toml` or in `STDF-Viewer.py`.
  Bumping both is therefore part of preparing a release. This differs from ProFiles, where the
  tag is the only source of the version (section 10).
- **C9 — draft only (open).** A tag prepares the release as a **draft**. Only the maintainer can
  see a draft; `releases/latest` ignores it; the update check never sees it. Publishing is the
  maintainer's click. Title: the tag. Notes: generated by GitHub from the merged pull requests,
  editable. ProFiles publishes automatically instead; the maintainer decides which NG does.
  Whatever is decided, the dry run of C23 is made with a draft.
- **C10 — order of work in the release run:** `guard` (C7, C8) and "Quality gates" on the
  tagged commit, then the four builds, then one closing job that collects the files and prepares
  the release. The closing job runs only if all four builds succeeded.
- **C11 — one build definition.** `build.yml` gains `workflow_call` so the release reuses it
  instead of copying it. `fail-fast` becomes `false`, so a stuck Mac leg never cancels the
  others. `ci.yml` gains `workflow_call` for the same reason.
- **C12 — file names follow upstream's convention, with the Mac architecture added:**
  `STDF-Viewer-<tag>-64bit-macOS-arm64.dmg`, `STDF-Viewer-<tag>-64bit-macOS-intel.dmg`,
  `STDF-Viewer-<tag>-64bit-ubuntu.deb`, `STDF-Viewer-<tag>-64bit-win10.zip`. This fixes the
  name collision from F1.
- **C13 — the Linux package's `Version:` is written from the tag** into the working copy of
  `DEBIAN/control` before the package is built. Nothing else in that file changes.
- **C14 — when the Mac arm leg gets no machine:** re-run the failed jobs of that run
  (`gh run rerun <id> --failed`; if that does not pick up the cancelled leg, re-run all jobs).
  The closing job then continues. Budget: at most three re-runs in one sitting, about an hour in
  all. If the leg still gets no machine, stop, say so plainly, and repeat at another time. The
  procedure in G6 records this.
- **C15 — tags are pushed to NG only.** The fork will carry `release.yml` too after `dev` is
  brought level, so a tag pushed to the fork would start a release there.

**Guards on the built installers**

- **C16 — start once.** Each build leg starts the frozen app once with
  `QT_QPA_PLATFORM=offscreen`, waits, and fails the leg if the app has exited within 15 seconds
  of starting. It then stops the app. This is NG's counterpart of the boot test ProFiles runs on
  its installed app.
- **C17 — NG's modules must be inside.** The Linux leg lists the modules inside the frozen app
  (PyInstaller's archive viewer is available, `pyinstaller` being a dev dependency) and fails if
  any of `deps.exporter.generator`, `deps.temperature`, `deps.dut_supersede`, `PIL.Image`,
  `xlsxwriter` is missing. This turns today's one-off manual check (F5) into a checked fact at
  every build.

**The release job, done the ProFiles way**

- **C26 — closing job.** It downloads the four artifacts into one folder, writes
  `checksums.txt` with the SHA-256 of the four files, and hands the five files to
  `softprops/action-gh-release@v3` with `generate_release_notes: true` and
  `fail_on_unmatched_files: true`. The installers are unsigned, so a checksum file is the only
  way a user can verify a download.
- **C27 — artifact options as in ProFiles.** Every build leg uploads with
  `if-no-files-found: error` and `retention-days: 7`. The release run belongs to a concurrency
  group that is never cancelled.

**Small code, configuration and documentation changes**

- **C18 — the update check looks at NG and copes with "no release yet".** In `checkNewVersion`
  the URL becomes `https://api.github.com/repos/falbany/STDF-Viewer-NG/releases/latest`, and an
  HTTP 404 is treated as "no newer release": the button shows the same "You're using the latest
  version." message as when nothing newer exists. The second part is needed because of F7:
  with the URL alone, the button would say "Cannot connect to Github" until the first real
  release exists. This is a few lines in one function, and it is the only change to application
  code in this work. The credit to upstream in the About box stays.
- **C19 — README badges** (`README.md` and `README_CN.md`): build badge and license badge point
  at NG; a badge for the CI workflow is added; upstream's Codacy badge is removed. The version
  and downloads badges are added with the first real release, so the page does not show two
  empty badges until then.
- **C20 — `docs/ng/RELEASING.md`**: the procedure from C7, C8, C14 and C15 in five steps, plus
  the "bring `dev` level" step from C21.
- **C28 — a `makefile` in the style of ProFiles.** `make help` is the default target. Targets:
  `install` (`uv sync --dev`), `run` (`uv run python STDF-Viewer.py`), `test` (pytest with the
  coverage flags), `lint-check`, `pylint`, `typecheck`, `check` (all five commands of C1 in
  order, read-only), `clean`. `make check` and CI run the same commands, which is G7. No
  Briefcase or publishing targets until NG#4.
- **C29 — Dependabot for GitHub Actions only**, weekly, as in ProFiles. Its `uv` entry needs a
  lock file, which NG does not track (F11).

**How the work lands**

- **C21 — after every merge into NG `main`, fork `dev` is brought level** with it
  (`git pull --ff-only ng main`, then push to `origin`). From then on `git push ng dev:main` is
  refused by design.
- **C22 — two pull requests.**
  - **PR-A:** `ci.yml`, `makefile`, `pytest-cov` in the dev group, plus this document. Its own
    check runs on it. After it is merged and "Quality gates" has passed on `main`, protection is
    switched on (C5, C6).
  - **PR-B:** `release.yml`, the `build.yml` changes, `workflow_call` on `ci.yml`,
    `dependabot.yml`, C18, C19, C20. It goes through the protection added after PR-A.
- **C23 — the dry run (G4).** After PR-B is merged: one scratch commit on top of `main` that
  sets the version to `0.0.1` in both files from C8, on a scratch branch pushed to NG, tagged
  `v0.0.1`, tag pushed. When the run ends: check the draft has the four files with the C12 names
  and plausible sizes, plus `checksums.txt`, and that no non-draft release exists. The
  maintainer may download the Mac arm file and try it. Then delete the draft release, the tag
  and the scratch branch.
- **C24 — the dry run's workflow runs are kept.** Deleting the draft, the tag and the branch
  removes the release itself. The runs and their logs stay in NG's Actions tab, visible to the
  public, on purpose: they are the only record of a complete release run to consult when making
  the first real one. The maintainer can delete them later if preferred.
- **C25 — work happens on the fork**, on a branch cut from `dev`, which is pushed to NG as the
  pull request's branch. This document is committed on that branch.

## 5. What is left to the builder

- The YAML itself. Reuse the action versions `build.yml` already pins (`actions/checkout@v7`,
  `astral-sh/setup-uv@v8.2.0`, `actions/cache@v6`, `actions/upload-artifact@v7`); pick the
  `download-artifact` major that matches `upload-artifact@v7`. Take the release job's structure
  from ProFiles's `release.yml`.
- Which system packages the check job needs for PyQt5 on Linux. Start from the `libxcb-*` and
  `libxkbcommon-x11-0` list the Linux build leg installs, without `xvfb`; add `libegl1` or
  `libgl1` if the first run shows a missing library; then trim.
- Whether the Rust build needs caching to keep the check under about 4 minutes.
- The start-once step per platform (C16): how to launch, poll, and stop a windowed executable
  from the runner's shell on each of the three systems, with generous timeouts.
- The exact shape of the 404 handling in `checkNewVersion` (C18), and whether that path gets a
  small unit test with a stubbed message box.
- The condition that keeps three of the four legs off pull requests (C4), and the path list of
  the dry run.
- The mapping from a matrix leg to its output file and its C12 name.
- The command that writes `Version:` into `DEBIAN/control` (C13).
- The tag-versus-code comparison (C8) and its error message, which should name both files.
- The branch-protection call and the repository merge-settings call (C5).
- How the closing job satisfies itself that four files exist before it writes the checksums.
- The exact commands of the dry run and its cleanup (C23).
- The wording of the `makefile` targets (C28), of `docs/ng/RELEASING.md` (C20) and of the badge
  edits (C19).
- Updating the text of issue NG#3, which still describes a Mac arm leg in the checks; C1
  supersedes it.

## 6. How we will know it works

- **A1** PR-A shows "Quality gates" green, with 1051 or more tests, coverage at or above 95 %
  and a pylint score at or above 10.0 in its log.
- **A2** After protection is on, the repository's branch settings show "Quality gates" as
  required and direct pushes refused.
- **A3** PR-B merges through a passing "Quality gates".
- **A4** The dry run ends with a draft release `v0.0.1` holding exactly four files with the C12
  names and `checksums.txt`, each installer of plausible size, and the start-once and
  module-list steps green in all four legs.
- **A5** After cleanup: `gh release list` is empty, the tag and the scratch branch are gone, and
  fork `dev` equals NG `main`.
- **A6** `grep` finds no `noonchen/STDF-Viewer` URL in a badge or in the update-check call. The
  credit lines in the README and the About box stay.
- **A7** With no release published, "Check For Updates" shows "You're using the latest
  version." and not "Cannot connect to Github".
- **A8** `make check` passes on the maintainer's machine and runs the same commands as CI.
- **A9** A pull request that touches `deps/` gets the Linux packaging dry run; one that touches
  only documentation does not.

If the Mac arm leg cannot get a machine during the dry run even after the re-runs of C14, A4 is
met with three files, the missing one is stated plainly to the maintainer, and the dry run is
repeated later. That is a known limit of the hosted machines, not of this design.

## 7. Risks

| Risk | Handling |
|------|----------|
| New workflows need fixes on their first runs | The dry run is a draft (C9, C23), so every mistake stays invisible; the dry run is where fixes happen |
| Mac arm machine not available (F2) | `fail-fast: false`, re-run failed jobs within the budget (C14), closing job waits for all four (C10) |
| Linux check job misses a Qt library | First run reveals it; the list is trimmed afterwards (section 5) |
| Start-once step is flaky on a slow runner | Generous timeouts; if it proves unreliable, it is reported and removed rather than left flaky |
| "Check For Updates" misleads before the first release | A 404 is handled as "no newer release" (C18), checked by A7 |
| The packaging dry run slows pull requests that touch `deps/` | It is not required (C4); a red dry run is looked at, but does not block |
| Dependencies resolve to new versions at tag time (F11) | Out of scope here; the weekly build (C4) gives early warning |
| Protection blocks the only maintainer | "Quality gates" is Linux-only and has no path filter (C1, C2); protection settings remain editable |

## 8. Needs the maintainer's go-ahead before it is done

These act outside the repository's files, with the maintainer's GitHub login:

1. Changing NG's branch protection and merge settings (C5).
2. Pushing branches and the `v0.0.1` tag to NG (C22, C23).
3. Creating and then deleting the draft release `v0.0.1` (C23).
4. The small change to the app's update check (C18), the only application code this work
   touches.

## 9. Review notes

An independent reviewer read the first version and raised three points. None needed the
maintainer's decision, so each was settled as a documented call:

1. Whether "every trace" of the dry run includes its workflow runs. Settled by C24: the runs
   stay, as the reference for the first real release.
2. The first version claimed the update check's errors were silent and that it ran at startup.
   Both were wrong (F7), which made the planned one-line URL change show a misleading dialog.
   Settled by C18 and checked by A7.
3. No limit on waiting for a Mac arm machine. Settled by the budget in C14.

## 10. Comparison with ProFiles

ProFiles is the maintainer's reference project for CI and packaging. Its `ci.yml`, `release.yml`,
`build-windows.yml`, `pyproject.toml` and `makefile` were read on 2026-12-14.

### Taken from ProFiles

| ProFiles habit | Where it lands here |
|---|---|
| Workflow `CI`, job "Quality gates", named steps | C1, C19 |
| `--fail-under` for pylint | C1 (level 10.0, NG's standing rule) |
| Coverage floor on tests | C1 (`pytest-cov`, floor 95 %, measured 97 % in F14) |
| Concurrency group that cancels superseded pull request runs | C3 |
| A `guard` job that checks the tag before anything is built | C7, C8, C10 |
| Packaging dry run on pull requests, with a boot test of the built app | C4 (Linux leg), C16 |
| `softprops/action-gh-release` with generated notes and `fail_on_unmatched_files` | C26 |
| `if-no-files-found: error`, `retention-days: 7`, release run never cancelled | C27 |
| `checksums.txt` next to the installers | C26 |
| Dependabot | C29 (GitHub Actions only) |
| `makefile` with `make help` and `make check` running the CI gates | C28 |

### Kept different on purpose (say if you want the ProFiles way)

| ProFiles | NG in this design | Why |
|---|---|---|
| Publishes automatically on tag; a `-` in the tag makes a pre-release | Draft, published by hand | **Open, C9.** The dry run stays a draft either way |
| Version derived from the tag; one source of truth | Version written in two files; tag must match (C8) | The app reads a constant in `STDF-Viewer.py`; deriving it means more application code than this work wants to touch. Good follow-up |
| `uv.lock` committed, `uv sync --locked` | No lock file (F11) | The packaging build replaces NumPy by hand and refreshes the lock on purpose. Good follow-up, separate from this work |
| `ruff format --check` is a gate | Not a gate | 9 files would be reformatted first (F13). Follow-up: one formatting commit, then add the gate |
| `ubuntu-latest`, `setup-uv@v7` | `ubuntu-22.04`, `setup-uv@v8.2.0` | Same image and same pin as NG's existing packaging build |
| Boot test runs the installed app with `--help` and checks the exit code | Start once, require it to stay up (C16) | NG's app is a windowed program without a `--help` that exits |
| Pre-commit hooks, issue and pull request templates, CODEOWNERS | Not added | Ruff is not clean outside the exporter; NG has one maintainer today |

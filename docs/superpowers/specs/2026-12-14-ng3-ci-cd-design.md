# NG#3 — Automatic checks and tag-triggered releases — Design

Status: APPROVED by the maintainer on 2026-12-15 · Written 2026-12-14, revised after review,
after comparing with the maintainer's ProFiles project, and after the maintainer's rulings that
version and lock file follow ProFiles and that a release is published by hand.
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

Two ProFiles habits become NG's rules as part of this:

3. **The tag is the version.** Nobody types a version number. The release tag is the only
   source, for the app, the packages and the file names.
4. **Dependencies are locked.** `uv.lock` is committed and every environment is installed from
   it, so the checks and the installers use the same versions.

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
| G4 | The release machinery is proven once on a throwaway version. The draft release and the tag are deleted afterwards. |
| G5 | The app's "Check For Updates" button looks at NG's releases, not upstream's. |
| G6 | A short written procedure exists for making a release. |
| G7 | The same checks can be run on the maintainer's machine with one command before opening a pull request. |
| G8 | The app's version comes from the git tag, in releases and in development checkouts. No file carries a typed version number. |
| G9 | Dependencies are installed from a committed lock file, in CI and on the maintainer's machine. |

### Non-goals

- Publishing a real release. That is a separate decision.
- Briefcase, code signing, notarization, an MSI or `.app` store package ([NG#4](https://github.com/falbany/STDF-Viewer-NG/issues/4)). The version mechanism chosen here is the one Briefcase builds on (G8).
- A `ruff format` gate. Nine files would have to be reformatted first (F13). Follow-up.
- Pre-release tags (`v4.2.0-rc.1`). The guard rejects them (F7).
- Linting or typing upstream's code beyond the current scope (`deps/exporter`).
- Auto-publishing releases: a tag prepares a draft and the maintainer publishes it (D7).
- Pre-commit hooks, issue templates, pull request template, CODEOWNERS.
- Changes to what the installers contain or how they are installed.
- Publishing the project to a package index. The root project becomes buildable only so that
  the version can be derived (C32).
- Any application code change other than the two small ones in C18 and C32.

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
- A version number typed by hand, anywhere.
- A release silently built as `0.0.0-dev` because the build could not see the tag.
- The checks test one set of dependency versions and the installers ship another.

## 3. Facts the design rests on

All verified on 2026-12-14 unless noted.

- **F1 — today's build** (`.github/workflows/build.yml`): matrix `windows-2022`, `ubuntu-22.04`,
  `macos-15` (arm64), `macos-15-intel`. It builds a NumPy wheel without BLAS from source and
  caches it per image, then swaps it into the project with `uv remove numpy` and
  `uv add numpy@file://…` in the working copy. `uv sync --dev` builds the Rust helper through
  maturin; the workflow never installs Rust, so the runner images provide it. PyInstaller
  freezes with one `.spec` per platform under `build_tools/`. Outputs:
  `build_tools/STDF-Viewer-macos.dmg` (both Mac legs write the **same file name**),
  `build_tools/STDF-Viewer-emptyDEB.deb`, `STDF_Viewer_win.zip` (holds `dist/STDF-Viewer/`).
  Each leg uploads one artifact named `STDF_Viewer_<matrix.os>`. `fail-fast: true` is set.
  The checkout is shallow. Triggers today: push to `main`, pull request into `main`, weekly
  schedule, manual.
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
- **F6 — the version today.** `STDF-Viewer.py` line 80 has `Version = "V4.1.0"`, used in exactly
  two other places: the comparison in the update check (about line 355) and the About box
  (about line 559). No test refers to it. `pyproject.toml` has `version = "4.1.0"`.
  `build_tools/STDF-Viewer-emptyDEB/DEBIAN/control` has `Version: 4.0.0` (stale).
- **F7 — the app's update check.** It runs only when the user clicks "Check For Updates" in the
  About box (`onAbout`, about line 580). It never runs at startup. `checkNewVersion` (about line
  346) calls `https://api.github.com/repos/noonchen/STDF-Viewer/releases/latest`, turns both
  tags into numbers with `lstrip("vV").split(".")`, and shows "<tag> is available!" if the latest
  is newer, otherwise "You're using the latest version." Any failure, including an HTTP 404 or a
  string it cannot parse, ends in the `except` block, which shows a "Cannot connect to Github"
  dialog with the error text. GitHub's `releases/latest` ignores drafts and pre-releases, and
  answers 404 while a repository has no release.
- **F8 — required checks plus path filters do not mix.** A workflow skipped by a path filter
  reports no status, and a required check that never reports blocks the merge forever. A check
  that is not required may be path-filtered without harm.
- **F9 — upstream's release convention.** Tag `V4.0.0` (2022), files
  `STDF-Viewer-V4.0.0-64bit-macOS-intel.dmg`, `STDF-Viewer-V4.0.0-64bit-ubuntu.deb`,
  `STDF-Viewer-V4.0.0-64bit-win10.zip`.
- **F10 — remotes.** `origin` is the fork (`falbany/STDF-Viewer`), `ng` is
  `falbany/STDF-Viewer-NG`. Fork `dev`, `origin/dev` and NG `main` are identical at `cbce736`.
- **F11 — the lock file today.** `uv.lock` is listed in `.gitignore`, so none is tracked.
  `uv.lock` exists on the maintainer's machine and is in sync with `pyproject.toml`
  (`uv lock --check` passes, which uv documents as equivalent to `--locked` for other commands;
  41 packages, NumPy 2.5.4). The tracked `requirements.txt` is a
  compiled list for the README's manual install; no workflow reads it. The maintainer's machine
  has uv 0.12.12 and Python 3.13.5, and no `.python-version` file.
- **F12 — NG's current settings.** No branch protection. Squash, rebase and merge commits are
  all allowed. Workflows get a read-only token by default. NG and the fork have no tags on
  GitHub (the local clone holds upstream's `V…` tags).
- **F13 — formatting is not uniform.** `uv run ruff format --check deps/exporter tests` reports
  that 9 of 23 files would be reformatted.
- **F14 — exporter coverage is 97 %.** Running the whole suite with
  `pytest --cov=deps/exporter` covers 2,976 statements and misses 79, in 18 s. `pytest-cov` is
  not in the dev group today.
- **F15 — the root project is not built today.** `pyproject.toml` has no `[build-system]`, so
  uv never builds or installs the project itself. The app is a script, `STDF-Viewer.py`, that
  imports the `deps` package next to it. ProFiles, by contrast, is a package: its version is
  derived by the `hatch-vcs` build hook, which runs whenever uv installs the project.

## 4. Decisions

### 4.1 Decided by the maintainer

- **D1** People who want the latest run the app with uv. Installers come with releases.
- **D2** A release builds the installers as today and attaches them.
- **D3** A change reaches NG's `main` only through a pull request, after the checks pass.
- **D4** A `v*` tag is what starts a release.
- **D5** This work ends "ready, not released": machinery proven on a throwaway draft, no public
  release.
- **D6** Version and lock file are done the ProFiles way: the tag is the single source of the
  version, and `uv.lock` is committed.
- **D7** A tag prepares a draft release. The maintainer looks at it and publishes it by hand;
  the release is never published by a workflow. (Decided 2026-12-15.)

### 4.2 Calls made by the author of this document (overrule any of them)

**Checks**

- **C1 — one required check job, Linux only, named like ProFiles.** Job `quality`, displayed as
  "Quality gates", on `ubuntu-22.04`, the same image the Linux installer is built on, with
  named steps. Steps: `uv sync --locked --dev` (plain NumPy from PyPI, not the custom no-BLAS
  build; it fails if `uv.lock` and `pyproject.toml` disagree);
  `uv run pytest --cov=deps/exporter --cov-fail-under=95`; `uv run ruff check deps/exporter`;
  `uv run pylint deps/exporter --fail-under=10.0`; `uv run pyright`. The pylint floor is the
  project's standing rule with ProFiles's mechanism; the coverage floor sits just under
  today's 97 % (F14). `pytest-cov` joins the dev group. The coverage flags are given on the
  command line in CI and in `make test`, not in `pyproject.toml`, so running one test file
  still works. A shallow checkout is enough here. Expected duration about 3 to 4 minutes;
  confirm on the first run.
- **C2 — triggers.** `pull_request` (any pull request, no path filter, see F8) and `push` to
  `main` and `dev`. The same file serves NG (target `main`) and the fork (target `dev`).
- **C3 — superseded runs are cancelled.** A new push to a pull request branch cancels that
  branch's running check, as in ProFiles. Never on tags.
- **C4 — when the installers are built.** After a merge to `main` (a docs-only push is skipped),
  by the weekly schedule, by hand, and by a tag. **In addition, a packaging dry run on pull
  requests**, as ProFiles does for its Windows installer: the Linux leg alone, only when the
  pull request touches `pyproject.toml`, `uv.lock`, `STDF-Viewer.py`, `deps/`, `build_tools/`
  or `build.yml`, and never a required check (F8). The other three legs stay off pull requests,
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
- **C8 — the guard makes sure the build will see the tag.** With the version derived from the
  tag (C32) there is no typed number to compare against. Instead the `guard` job fails, before
  anything is built, unless the tag has the C7 shape, points at the commit that was checked
  out, and the history is complete (`git describe --tags --exact-match HEAD` names the tag).
  Each build leg then repeats the last part in its own way: it reads the version hatch-vcs
  derived and stops, before anything is packaged, if that differs from the tag without its
  `v`. Together these are what stand between NG and a release silently built as `0.0.0-dev`.
- **C9 — draft only (D7).** A tag prepares the release as a **draft**. Only the maintainer can
  see a draft; `releases/latest` ignores it; the update check never sees it. Publishing is the
  maintainer's click. Title: the tag. Notes: generated by GitHub from the merged pull requests,
  editable. ProFiles publishes automatically; the maintainer chose the draft for NG, so that an
  installer can be tried before anyone can download it.
- **C10 — order of work in the release run:** `guard` (C7, C8) and "Quality gates" on the
  tagged commit, then the four builds, then one closing job that collects the files and prepares
  the release. The closing job runs only if all four builds succeeded.
- **C11 — one build definition.** `build.yml` gains `workflow_call` so the release reuses it
  instead of copying it. `fail-fast` becomes `false`, so a stuck Mac leg never cancels the
  others. `ci.yml` gains `workflow_call` for the same reason.
- **C12 — file names follow upstream's convention, with the Mac architecture added:**
  `STDF-Viewer-<tag>-64bit-macOS-arm64.dmg`, `STDF-Viewer-<tag>-64bit-macOS-intel.dmg`,
  `STDF-Viewer-<tag>-64bit-ubuntu.deb`, `STDF-Viewer-<tag>-64bit-win10.zip`. This fixes the
  name collision from F1. Installers built outside a release carry the derived version instead
  of a tag (C32).
- **C13 — the Linux package's `Version:` is written from the derived version** into the working
  copy of `DEBIAN/control` before the package is built. Nothing else in that file changes.
- **C14 — when the Mac arm leg gets no machine:** re-run the failed jobs of that run
  (`gh run rerun <id> --failed`; if that does not pick up the cancelled leg, re-run all jobs).
  The closing job then continues. Budget: at most three re-runs in one sitting, about an hour in
  all. If the leg still gets no machine, stop, say so plainly, and repeat at another time. The
  procedure in G6 records this.
- **C15 — tags are pushed to NG only.** The fork will carry `release.yml` too after `dev` is
  brought level, so a tag pushed to the fork would start a release there.

**The version comes from the tag, the ProFiles way**

- **C32 — `hatch-vcs` derives the version, as in ProFiles.** In `pyproject.toml`: `version` is
  removed and `dynamic = ["version"]` takes its place; a `[build-system]` with `hatchling` and
  `hatch-vcs`; `[tool.hatch.version]` with `source = "vcs"` and
  `fallback-version = "0.0.0-dev"`; a `vcs` build hook with
  `version-file = "deps/_version.py"`. Consequences, all intended:
  - uv now builds and installs the root project (F15), and each time it builds it writes
    `deps/_version.py`, which is ignored by git. In a development checkout that file can lag a
    few commits behind until uv builds again, as in ProFiles; a release build always starts
    from a fresh build. What may go into a wheel of the root project does not matter and is
    kept to the minimum.
  - `STDF-Viewer.py` reads the version from that file: `Version` becomes `"V"` plus the derived
    version, and `"V0.0.0-dev"` when the file is absent (the README's manual pip install). Its
    two uses (F6) stay as they are.
  - The scheme is `hatch-vcs`'s default, the one ProFiles ships with: at a tag the version is
    the tag; after a tag it is the next patch with a development suffix and a commit id, as in
    `4.1.1.dev12+g1a2b3c4`; before any tag it is `0.1.dev…`. NG has no tag yet (F12), so
    installers built from `main` carry a `0.1.dev…` version until the first release.
  - File names (C12) and the Linux package version (C13) use the derived version.
- **C34 — full history where the version matters.** `hatch-vcs` needs the history and the tags;
  in a shallow checkout it silently falls back to `0.0.0-dev`, as ProFiles's workflow comments
  warn. So the four build legs and the `guard` job check out with full history
  (`fetch-depth: 0`), as ProFiles does. The check job stays shallow (C1).
- **C18 — the update check looks at NG and copes with development versions.** In
  `checkNewVersion` the URL becomes `https://api.github.com/repos/falbany/STDF-Viewer-NG/releases/latest`.
  The two version strings are read by their first three numbers, so `4.1.1.dev12+g…` no longer
  ends in "Cannot connect to Github". An HTTP 404 is treated as "no newer release": the button
  shows the same "You're using the latest version." message as when nothing newer exists.
  Without these, the button would mislead until the first real release exists (F7). This and
  C32 are the only two changes to application code in this work. The credit to upstream in the
  About box stays.

**Dependencies are locked, the ProFiles way**

- **C30 — `uv.lock` is committed.** It leaves `.gitignore`. The lock on the maintainer's machine,
  in sync today (F11), is the first committed version. Every environment is installed with
  `uv sync --locked`: the check job (C1) and `make install` (C28). A change to `pyproject.toml`
  without the matching lock fails the check instead of being resolved differently on each
  machine.
- **C31 — a `.python-version` file with `3.13` is committed**, so uv picks the same interpreter
  everywhere. ProFiles pins a patch version; `3.13` alone avoids making a machine download a
  patch it does not have.
- **C33 — the packaging build stops re-resolving dependencies.** Today it runs
  `uv lock --refresh` before installing (F1), which picks the newest version of everything on
  every build. With a lock, that would make the installers ship versions the checks never
  tested. The refresh goes; the build starts from the committed lock and keeps replacing only
  NumPy with its custom wheel, in its working copy.
- **C29 — Dependabot for `uv` and for GitHub Actions**, weekly, minor and patch updates
  grouped, as in ProFiles. Each Dependabot pull request goes through "Quality gates".

**Guards on the built installers**

- **C16 — start once.** Each build leg starts the frozen app once with
  `QT_QPA_PLATFORM=offscreen`, waits, and fails the leg if the app has exited within 15 seconds
  of starting. It then stops the app. This is NG's counterpart of the boot test ProFiles runs on
  its installed app.
- **C17 — NG's modules must be inside.** The Linux leg lists the modules inside the frozen app
  (PyInstaller's archive viewer is available, `pyinstaller` being a dev dependency) and fails if
  any of `deps.exporter.generator`, `deps.temperature`, `deps.dut_supersede`, `deps._version`,
  `PIL.Image`, `xlsxwriter` is missing. This turns today's one-off manual check (F5) into a
  checked fact at every build.

**The release job, done the ProFiles way**

- **C26 — closing job.** It downloads the four artifacts into one folder, writes
  `checksums.txt` with the SHA-256 of the four files, and hands the five files to
  `softprops/action-gh-release@v3` with `generate_release_notes: true` and
  `fail_on_unmatched_files: true`. The installers are unsigned, so a checksum file is the only
  way a user can verify a download.
- **C27 — artifact options as in ProFiles.** Every build leg uploads with
  `if-no-files-found: error` and `retention-days: 7`. The release run belongs to a concurrency
  group that is never cancelled.

**Small configuration and documentation changes**

- **C19 — README badges** (`README.md` and `README_CN.md`): build badge and license badge point
  at NG; a badge for the CI workflow is added; upstream's Codacy badge is removed. The version
  and downloads badges are added with the first real release, so the page does not show two
  empty badges until then. The "Using uv" section installs with `uv sync --locked`.
- **C20 — `docs/ng/RELEASING.md`**: the procedure in five steps (merge, tag, push the tag to
  NG, re-run the Mac arm leg if it got no machine, look at the draft and publish it), plus the
  "bring `dev` level" step from C21.
- **C28 — a `makefile` in the style of ProFiles.** `make help` is the default target. Targets:
  `install` (`uv sync --locked --dev`), `run` (`uv run python STDF-Viewer.py`), `test` (pytest
  with the coverage flags), `lint-check`, `pylint`, `typecheck`, `check` (all five commands of
  C1 in order, read-only), `clean`. `make check` and CI run the same commands, which is G7. No
  Briefcase or publishing targets until NG#4.

**How the work lands**

- **C21 — after every merge into NG `main`, fork `dev` is brought level** with it
  (`git pull --ff-only ng main`, then push to `origin`). From then on `git push ng dev:main` is
  refused by design.
- **C22 — two pull requests.**
  - **PR-A:** `ci.yml`, `makefile`, `pytest-cov` in the dev group, `uv.lock` and
    `.python-version` committed and out of `.gitignore`, plus this document. Its own check runs
    on it. After it is merged and "Quality gates" has passed on `main`, protection is switched
    on (C5, C6).
  - **PR-B:** `release.yml`, the `build.yml` changes, `workflow_call` on `ci.yml`,
    `dependabot.yml`, the version mechanism (C32, C34), C18, C19, C20. It goes through the
    protection added after PR-A.
- **C23 — the dry run (G4).** After PR-B is merged: tag the head of `main` as `v0.0.1` and push
  the tag to NG. Nothing else is needed, because the version comes from the tag (C32). When the
  run ends: check the draft has the four files with the C12 names and plausible sizes, plus
  `checksums.txt`, and that no non-draft release exists. The maintainer may download the Mac arm
  file and try it; its About box should say `V0.0.1`. Then delete the draft release and the tag.
  The draft is deleted, never published.
- **C24 — the dry run's workflow runs are kept.** Deleting the draft and the tag removes the
  release itself. The runs and their logs stay in NG's Actions tab, visible to the public, on
  purpose: they are the only record of a complete release run to consult when making the first
  real one. The maintainer can delete them later if preferred.
- **C25 — work happens on the fork**, on a branch cut from `dev`, which is pushed to NG as the
  pull request's branch. This document is committed on that branch.

## 5. What is left to the builder

- The YAML itself. Reuse the action versions `build.yml` already pins (`actions/checkout@v7`,
  `astral-sh/setup-uv@v8.2.0`, `actions/cache@v6`, `actions/upload-artifact@v7`), plus
  `actions/download-artifact@v4` and `softprops/action-gh-release@v3`, the two ProFiles's
  release workflow runs with (the major numbers of `download-artifact` and `upload-artifact`
  do not run in step). Take the release job's structure from ProFiles's `release.yml`, and its
  `fetch-depth: 0` comments as the model for C34.
- The helper scripts for C16, C17 and C8 live under `scripts/`. Not under `packaging/`: a
  directory of that name on the import path hides the `packaging` library that pytest itself
  needs.
- The hatch configuration beyond what C32 fixes: what the root project's wheel may contain
  (keep it minimal), and whether `hatch-vcs` needs any `raw-options`. ProFiles's `pyproject.toml`
  is the model.
- How the editable install of the root project coexists with PyInstaller's analysis, which
  finds `deps` next to the script today (F15). Confirm on the first build of each platform.
- Which system packages the check job needs for PyQt5 on Linux. Start from the `libxcb-*` and
  `libxkbcommon-x11-0` list the Linux build leg installs, without `xvfb`; add `libegl1` or
  `libgl1` if the first run shows a missing library; then trim.
- Whether the Rust build needs caching to keep the check under about 4 minutes.
- The start-once step per platform (C16): how to launch, poll, and stop a windowed executable
  from the runner's shell on each of the three systems, with generous timeouts.
- The exact shape of the 404 handling and of the three-number reading in `checkNewVersion`
  (C18), and whether these paths get small unit tests with a stubbed message box.
- The exact wording of the fallback in `STDF-Viewer.py` when `deps/_version.py` is absent (C32).
- The condition that keeps three of the four legs off pull requests (C4), and the path list of
  the dry run.
- The mapping from a matrix leg to its output file and its C12 name, and how the derived version
  is obtained in a build leg.
- The command that writes `Version:` into `DEBIAN/control` (C13).
- The guard's checks and error messages (C8).
- The branch-protection call and the repository merge-settings call (C5).
- How the closing job satisfies itself that four files exist before it writes the checksums.
- The exact commands of the dry run and its cleanup (C23).
- The wording of the `makefile` targets (C28), of `docs/ng/RELEASING.md` (C20), of the README
  edits (C19) and of `dependabot.yml` (C29).
- Updating the text of issue NG#3, which still describes a Mac arm leg in the checks; C1
  supersedes it.

## 6. How we will know it works

- **A1** PR-A shows "Quality gates" green, with 1051 or more tests, coverage at or above 95 %
  and a pylint score at or above 10.0 in its log, installed with `uv sync --locked`.
- **A2** After protection is on, the repository's branch settings show "Quality gates" as
  required and direct pushes refused.
- **A3** PR-B merges through a passing "Quality gates".
- **A4** The dry run ends with a draft release `v0.0.1` holding exactly four files with the C12
  names and `checksums.txt`, each installer of plausible size, and the start-once and
  module-list steps green in all four legs.
- **A5** After cleanup: `gh release list` is empty, the tag is gone, and fork `dev` equals NG
  `main`.
- **A6** `grep` finds no `noonchen/STDF-Viewer` URL in a badge or in the update-check call. The
  credit lines in the README and the About box stay.
- **A7** With no release published, "Check For Updates" shows "You're using the latest
  version." and not "Cannot connect to Github".
- **A8** `make check` passes on the maintainer's machine and runs the same commands as CI.
- **A9** A pull request that touches `deps/` gets the Linux packaging dry run; one that touches
  only documentation does not.
- **A10** In the release run, the `guard` job reports the derived version as `0.0.1`, and the
  Mac arm file, when the maintainer tries it, says `V0.0.1` in its About box.
- **A11** After `uv sync --locked` on the maintainer's machine, the app run from source shows a
  development version in its About box, not `V0.0.0-dev`; and `git status` stays clean.
- **A12** No file in the repository carries a typed application version number any more:
  `grep` for `4.1.0` finds it in neither `pyproject.toml` nor `STDF-Viewer.py`.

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
| A release is built without its tag being visible, so it says `0.0.0-dev` | Full history in every build leg (C34) and the `guard` job (C8), checked by A10 |
| Building the root project changes how PyInstaller finds `deps` | Confirmed on the first build of each platform (section 5); C17 fails the build if a module went missing |
| `uv sync` becomes slower for people who run from source, because the root project is now built | A few seconds and two small downloads on the first run; `uv sync --locked` is also what makes their versions match the installers |
| The lock disagrees with `pyproject.toml` after a careless edit | "Quality gates" fails with uv's own message; `make install` reproduces it on the maintainer's machine |
| Dependabot pull requests pile up | Weekly, minor and patch grouped (C29); each is an ordinary pull request |
| The packaging build edits the lock in its working copy to swap NumPy | Expected (C33); nothing is committed there |

## 8. Needs the maintainer's go-ahead before it is done

These act outside the repository's files, with the maintainer's GitHub login:

1. Changing NG's branch protection and merge settings (C5).
2. Pushing branches and the `v0.0.1` tag to NG (C22, C23).
3. Creating and then deleting the draft release `v0.0.1` (C23).
4. The two small changes to the app: where its version comes from, and the update check (C18,
   C32).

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
| `uv.lock` committed, `uv sync --locked` | C30, C1, C28 (D6) |
| `.python-version` tracked | C31 |
| Version derived from the tag by `hatch-vcs`, never typed | C32, C8, C34 (D6) |
| Full history in builds that derive the version | C34 |
| `--fail-under` for pylint | C1 (level 10.0, NG's standing rule) |
| Coverage floor on tests | C1 (`pytest-cov`, floor 95 %, measured 97 % in F14) |
| Concurrency group that cancels superseded pull request runs | C3 |
| A `guard` job that checks the tag before anything is built | C7, C8, C10 |
| Packaging dry run on pull requests, with a boot test of the built app | C4 (Linux leg), C16 |
| `softprops/action-gh-release` with generated notes and `fail_on_unmatched_files` | C26 |
| `if-no-files-found: error`, `retention-days: 7`, release run never cancelled | C27 |
| `checksums.txt` next to the installers | C26 |
| Dependabot, weekly, minor and patch grouped | C29 |
| `makefile` with `make help` and `make check` running the CI gates | C28 |

### Kept different on purpose (say if you want the ProFiles way)

| ProFiles | NG in this design | Why |
|---|---|---|
| No required status check; administrators may bypass the protection; squash, rebase and merge commits all allowed (settings read 2026-12-15) | "Quality gates" is required, administrators are not exempt, merge commits only (C5) | Fork `dev` must stay identical to NG `main` (F10), and the maintainer chose the pull-request route (D3) |
| Publishes automatically on tag; a `-` in the tag makes a pre-release | Draft, published by hand (D7) | An installer can be tried before anyone can download it, which matters while installers are unsigned and the Mac arm build is the unreliable one (F2) |
| `.python-version` pins a patch version (`3.13.5`) | Pins `3.13` (C31) | No machine is made to download a patch it lacks |
| The project is a real package with a web front end and Briefcase targets | The root project is built only so the version hook runs; no Briefcase targets yet | NG#4 adds Briefcase on top of this |
| `ruff format --check` is a gate | Not a gate | 9 files would be reformatted first (F13). Follow-up: one formatting commit, then add the gate |
| `ubuntu-latest`, `setup-uv@v7` | `ubuntu-22.04`, `setup-uv@v8.2.0` | Same image and same pin as NG's existing packaging build |
| Boot test runs the installed app with `--help` and checks the exit code | Start once, require it to stay up (C16) | NG's app is a windowed program without a `--help` that exits |
| Pre-commit hooks, issue and pull request templates, CODEOWNERS | Not added | Ruff is not clean outside the exporter; NG has one maintainer today |

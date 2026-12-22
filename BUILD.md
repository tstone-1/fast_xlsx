# Build & Release Guide

## Prerequisites

- Rust toolchain (stable): https://rustup.rs/
- Python 3.11+ (Python 3.14.10 is pinned for local development)
- uv: https://docs.astral.sh/uv/

## Local Development

### Setup

```bash
# Clone and enter directory
git clone https://github.com/tstone-1/xlsxturbo.git
cd xlsxturbo

# Create/sync the pinned environment and build the extension
uv sync --extra dev
uv run --no-sync maturin develop --release
```

**Every `uv run` in this repo needs `--no-sync`.** A plain `uv run` first syncs `.venv`
exactly to `uv.lock` with no extras: it uninstalls the `dev` extras (pytest, ruff,
pyright, maturin), the test and docs requirements, and replaces the `maturin develop`
build with its own. Measured with `uv sync --dry-run`: 54 packages removed. The 1.5.1
release hit this at step 3 of the release process, when pytest disappeared between
the rebuild and the test run.

### Running Tests

```bash
# Rust unit tests (the same profile CI uses; a plain `cargo test` also works,
# but the numbers a debug build prints are not the ones to write down)
cargo test --release

# Python integration tests
uv run --no-sync pytest tests/
```

### Code Quality Checks

```bash
# Format check (must pass before commit)
cargo fmt --check

# Linter (must pass with no warnings)
cargo clippy --all-targets -- -D warnings

# Format code (if check fails)
cargo fmt
```

## Pre-Push Checklist

Before pushing to main or creating a PR, verify all checks pass locally.

**These commands are copied verbatim from `.github/workflows/ci.yml`, flags included.**
That matters: a checklist that is weaker than the gate it exists to satisfy buys false
confidence, and the failure then arrives after the push. If you change a gate in CI,
change it here in the same commit. Two of these once drifted — `ruff` was missing
`scripts` and `cargo test` was missing `--release` — so a clean local run could still
go red on `main`. The reconciliation that fixed those then gave steps 6-8 only the
Unix venv path, which fails on Windows: **a checklist is only as good as its worst
platform**, so keep both columns below in step.

Platform-independent steps:

```bash
# 1. Format check                                    (CI: lint)
cargo fmt --check

# 2. Linter, warnings are errors                     (CI: lint)
cargo clippy --all-targets -- -D warnings

# 3. Rust tests, in release mode as CI runs them     (CI: test)
cargo test --release

# 4. Build the extension into the venv
maturin develop --release

# 9. Capability matrix is not stale                  (CI: python-test, via pytest)
python scripts/gen_capability_matrix.py --check

# 10. Supply chain                                   (CI: cargo audit / pip-audit)
cargo audit --deny warnings

# 11. Action pins still name their SHAs              (CI: Action pin comments)
bash .github/scripts/check-action-pins.sh

# 12. Documentation site builds                      (CI: Docs / Build site)
zensical build --strict
```

Step 12 needs the documentation dependencies in the venv, which the `dev` extras do not
carry: `uv pip install -r requirements-docs.txt`. Nothing else builds the site locally, so
until it was added here a broken link was found by CI after the push — three factual
errors sat on `docs/api-reference.md` that way. `--strict` is the whole point: without it
Zensical reports a link to a missing page or anchor as a warning and exits 0. A page
missing from the nav is caught by `tests/test_docs_site.py`, not by the build.

Steps 5-8 run tools from the project-local `.venv`, whose executables live in
`Scripts/` on Windows and `bin/` on macOS/Linux. This repo is worked on from both, so
take the column for the machine you are on — the same venv-path pair `AGENTS.md`
documents:

| # | Gate | CI job | Windows | macOS / Linux |
|---|------|--------|---------|---------------|
| 5 | pytest | `python-test*` | `.venv\Scripts\python.exe -m pytest tests/ -v` | `.venv/bin/python -m pytest tests/ -v` |
| 6 | ruff — note `scripts` | `python-lint` | `.venv\Scripts\ruff.exe check python tests benchmarks scripts` | `.venv/bin/ruff check python tests benchmarks scripts` |
| 7 | bandit | `python-lint` | `.venv\Scripts\bandit.exe -c pyproject.toml -r python` | `.venv/bin/bandit -c pyproject.toml -r python` |
| 8 | pyright | `python-lint` | `.venv\Scripts\pyright.exe` | `.venv/bin/pyright` |

Step 5 carries CI's `-v`, which is the flag the `python-test*` jobs run; the release
smoke test runs the same suite with `-q`. The two differ in verbosity only.

Steps 1-9 must succeed before pushing. Steps 10-12 rarely fail from a code change, but
they are gates on `main`, so a release must not skip them. Step 12 is triggered in CI only
by a change under `docs/`, `mkdocs.yml` or `requirements-docs.txt` — run it whenever you
touch one of those.

CI additionally runs `pip-audit`, CodeQL for Python and Rust, and — on pull requests
only — dependency review. Those need no local equivalent.

## Release Process

### 1. Update Version

Update version in both files (must match):

- `Cargo.toml`: `version = "X.Y.Z"`
- `pyproject.toml`: `version = "X.Y.Z"`

Follow SemVer:
- MAJOR: Breaking API changes
- MINOR: New features (backward compatible)
- PATCH: Bug fixes (backward compatible)

### 2. Update CHANGELOG.md

Work in progress accumulates under a single `## [Unreleased]` heading. Releasing means
renaming only the whole heading line (leave inline examples unchanged) to `## [X.Y.Z] - YYYY-MM-DD`, so the entry gains:

- The version number
- The date
- Any remaining summary of changes and breaking changes

**Do not write the version into the heading before release** — `## [X.Y.Z] - Unreleased`
is matched by `.github/scripts/release-notes.sh`, because it matches `## [<version>]` as a
prefix and ignores the rest of the line. A tag pushed against that heading publishes a
GitHub Release whose notes say Unreleased, with nothing failing. `## [Unreleased]` matches
no tag, so forgetting this step fails the Release workflow's first job instead, before
anything is built or uploaded. `tests/test_ci_config.py` enforces it.

### 3. Re-lock and Re-run the Suite

The version bump is a code change, and several tests are coupled to it: `uv.lock`
pins this project itself, `SECURITY.md`'s support table has to name the new minor
line, and `CHANGELOG.md`'s heading must carry a version and a date. Running the
suite before the edit and not after it hides all three. Rebuild first: the
build-currency and version tests must exercise the new extension, and the license
notice must match the refreshed Rust dependency versions. Run the remaining
Pre-Push Checklist gates once the release changes are complete.

```bash
uv lock                                   # uv.lock pins this project's own version
cargo update                              # refresh Cargo.lock, including the root version
git diff --stat -- Cargo.lock             # must list the lockfile; cargo's output is not proof
uv run --no-sync python scripts/gen_third_party_licenses.py --write
uv run --no-sync maturin develop --release # rebuild the extension after the version bump
.venv/bin/python -m pytest tests/ -q        # Windows: .venv\Scripts\python.exe
```

**Read cargo's `Downgrading` lines before keeping the lockfile.** Cargo resolves only
releases at least 3 days old, so a crate taken early for a security fix goes back to the
older version while the fix is younger than that. On 2026-12-11 `cargo update` took serde
from 1.0.230 back to 1.0.228, undoing the move off the yanked 1.0.229. In that case restore
the lockfile (`git checkout -- Cargo.lock`) and run `cargo update --workspace`, which moves
only this project's own version; 1.16.0 was released that way.

1.3.0 is why this step is written down. The suite was green before the bump, only
the two version-coupled modules were re-run after it, and `main` went red on
`SECURITY.md` still naming 1.2.x as the current line -- a guard doing its job,
after the push rather than before it.

### 4. Commit Version Bump

```bash
git add Cargo.toml Cargo.lock pyproject.toml CHANGELOG.md uv.lock SECURITY.md THIRD-PARTY-LICENSES.md
git commit -m "Release X.Y.Z: <one-line summary of what ships>"
git push origin main
```

The `Release X.Y.Z: ...` subject is the convention every release since 0.17.0 has used;
`.github/scripts/release-notes.sh` does not depend on it, but the history is easier to
read when it is consistent.

### 5. Check Dependabot PRs

Before releasing, review open Dependabot PRs:

1. Go to: https://github.com/tstone-1/xlsxturbo/pulls
2. Check for open Dependabot PRs (dependency updates)
3. For each PR, decide:
   - **Merge** if CI passes and update is safe
   - **Close** if update causes issues or is not needed yet
   - **Defer** to next release (document why)

Don't release with unreviewed dependency PRs piling up.

**A cargo PR that moves a crate the wheel ships fails CI, and that failure is not about the
crate.** Dependabot rewrites `Cargo.lock` and cannot regenerate `THIRD-PARTY-LICENSES.md`,
so `test_the_notice_names_the_versions_we_ship` fails in the `python-test*` jobs and
fail-fast cancels their other legs. The pyo3 0.29.3 PR did exactly this. Read the failed job
to confirm that test is the only failure, then take the update on `main` instead of merging
the PR:

```bash
cargo update -p <crate>
git diff --stat -- Cargo.lock
uv run --no-sync python scripts/gen_third_party_licenses.py --write
```

Dependabot closes its PR once `main` carries the version.

### 6. Verify CI Passes

**IMPORTANT:** Before creating a release tag, verify GitHub Actions succeed.

1. Go to: https://github.com/tstone-1/xlsxturbo/actions
2. Check the latest push to `main`
3. Verify all CI jobs are green:
   - **CI / test (push)** - Rust tests pass
   - **CI / python-test, python-test-windows, python-test-macos (push)** - pytest passes against a maturin-built wheel on each OS
   - **CI / lint (push)** - Format and clippy pass
   - **CI / python-lint (push)** - ruff, bandit, and pyright pass
   - **CI / cargo audit, pip-audit, CodeQL, Action pin comments (push)** - supply-chain gates
   - **CI / Coverage (informational) (push)** - a failure here means the measurement broke,
     not that coverage fell; it still has to be diagnosed before a release

4. Or read the same answer from the API, which is what a script must do:

   ```bash
   gh run list --workflow ci.yml --branch main --limit 1 \
     --json headSha,status,conclusion \
     --jq '"\(.[0].headSha[0:7]) \(.[0].status) \(.[0].conclusion // "-")"'
   ```

   The `headSha` is not optional — it is what ties the verdict to the commit about to be
   tagged. Read `conclusion` and nothing else. **Do not gate on the exit code of
   `gh run watch --exit-status`**: it is correct on its own, but any command chained after
   it on the same line (`tail`, `echo`) replaces the status with its own, and the shell then
   reports success for a failed run.

Do NOT proceed if CI is failing.

### 7. Create Release Tag

```bash
git tag vX.Y.Z
git push origin vX.Y.Z
```

### 8. Verify Release Workflow

After pushing the tag:

1. Go to: https://github.com/tstone-1/xlsxturbo/actions
2. Watch the **Release** workflow
3. Verify all jobs succeed:
   - **Check tag, version and release notes** (`release-check`) - runs first, and every
     build job and the PyPI upload wait for it. It fails when the tag is not `v` plus the
     version in both `pyproject.toml` and `Cargo.toml`, or when `CHANGELOG.md` has no
     section for the tag. A manual run checks a tag if one was selected and skips the tag
     checks on a branch. Only a tag push can publish.
   - **linux** (x86_64, aarch64)
   - **windows** (x64)
   - **macos** (x86_64, aarch64)
   - **sdist** - checks the source archive exists, is nonempty and matches the package version.
   - **sbom** - generates a CycloneDX inventory for each shipped Rust target, using the
     extension build features. Each filename includes its target triple. Both publication
     jobs require all five nonempty reports.
   - **smoke-test** - one leg per published wheel, each on a runner of that wheel's own
     architecture (ubuntu-latest, ubuntu-24.04-arm, windows-latest, macos-latest,
     macos-15-intel). Each asserts the downloaded wheel's platform tag before running
     pytest against it, so a leg cannot silently test some other wheel twice.
   - **Publish to PyPI**
   - **Create GitHub Release** - attaches the wheels and SBOMs, with notes sliced out of
     `CHANGELOG.md` by the same script `release-check` ran

### 9. Verify PyPI Publication

1. Check the version and published files at `https://pypi.org/pypi/xlsxturbo/X.Y.Z/json`.
2. From a temporary directory outside the checkout, install the exact release and verify the import.
   The package-specific age exception admits the new upload while other packages keep the usual cutoff.
   `--refresh-package` is needed because uv answers from its cached index: without it the 1.15.2 check
   failed with "there is no version of xlsxturbo==1.15.2" minutes after PyPI listed all six files.
   The same error can still appear with the flag in the first minutes after the upload, as with 1.19.0:
   wait a minute and run the command again.

   ```bash
   uv run --no-project --refresh-package xlsxturbo --exclude-newer-package "xlsxturbo=0 days" --with xlsxturbo==X.Y.Z python -c "import xlsxturbo; assert xlsxturbo.__version__ == 'X.Y.Z'"
   ```

## Troubleshooting

### CI Lint Fails

```bash
# Check what needs formatting
cargo fmt --check

# Auto-fix formatting
cargo fmt

# Check clippy warnings
cargo clippy --all-targets -- -D warnings
```

### Release Workflow Fails

1. Check which job failed in GitHub Actions
2. Common issues:
   - **Build fails**: Check Cargo.toml dependencies
   - **PyPI publish fails**: Check PyPI trusted publisher settings
   - **Wheel build fails**: Check maturin configuration

### Maturin Develop Doesn't Update

If changes aren't reflected after `maturin develop`:

```bash
# Resync and rebuild the editable extension
uv sync --extra dev
uv run --no-sync maturin develop --release
```

## GitHub Actions Summary

| Workflow | Trigger | Jobs |
|----------|---------|------|
| CI | Push/PR to main | `test` (`cargo test --release` + build), `python-test` / `python-test-windows` / `python-test-macos` (pytest against a maturin-built wheel per OS), `lint` (fmt + clippy), `python-lint` (ruff + bandit + pyright), `coverage` (informational), `cargo-audit`, `pip-audit`, `codeql` (python, rust), `action-pins`, `dependency-review` (pull requests only) |
| Release | Push tag `v*` (a manual run builds and tests but publishes nothing) | `release-check` (tag equals the package version, CHANGELOG section exists; needed by every build job and by `release`), `linux` (x86_64, aarch64), `windows` (x64), `macos` (x86_64, aarch64), `sdist`, `sbom`, `smoke-test` (five legs, one per published wheel, each on a runner of that wheel's architecture), `release` (PyPI publish, after every job above, `sbom` included), `github-release` (tagged Release with wheels and SBOMs) |

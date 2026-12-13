# Build, test and release

Moved verbatim from `AGENTS.md` on 2026-11-15, which keeps one index line per section.

## cargo update and the license notice

Moved from `AGENTS.md`'s Git Workflow rule on 2026-12-11. Confirm the lockfile changed whenever cargo printed `Updating` lines (on 2026-09-30 `cargo update` printed 55 updates and exited 0 three times in a row without writing the lockfile). The notice lists a version beside every crate, so a lock refresh makes it stale; the 1.3.0
release commit refreshed the lock and shipped a notice naming the previous version of five
crates — `rust_xlsxwriter 0.98.2` in the release that moved it to 0.99.0 — and the guard
compared names only until 2026-09-02. It compares versions now, so
forgetting this fails `tests/test_third_party_licenses.py` rather than shipping.

## The project-local venv

This repo uses a project-local `.venv` (an exception to any central-venv convention). Test deps (`pytest pandas polars openpyxl`) must be installed there; if they are missing, `pytest` can resolve to a system Python with a stale extension and report bogus signature mismatches. Verify the interpreter in the pytest header is `.venv\Scripts\python.exe`; recover with `uv pip install -e ".[dev]" -r requirements-test.txt -r requirements-docs.txt` and rebuild via `maturin develop --release`.

## Never run a bare uv run

**Never run a bare `uv run` here; always `uv run --no-sync`** (or `--no-project` for a throwaway `--with` environment). A plain `uv run` first syncs `.venv` exactly to `uv.lock` with no extras, which uninstalls pytest, ruff, pyright, maturin, pandas, polars and mkdocs (54 packages by `uv sync --dry-run`) and replaces the `maturin develop` build. That is the usual way the test deps go missing: during the 1.5.1 release, BUILD.md's own rebuild step (then without `--no-sync`) removed pytest one line before the suite was due to run. `tests/test_ci_config.py::TestUvRunDoesNotResyncTheVenv` fails on a bare `uv run` in `BUILD.md`, `AGENTS.md`, `CONTRIBUTING.md` or `dev-docs/*.md`.

## A new third-party import in a test goes in requirements-test.txt

**A new third-party import in a test cannot be validated locally — add it to `requirements-test.txt`.** The local `.venv` holds the whole `dev` extras, but the CI test jobs and the release smoke test install only `requirements-test.txt`, so the local environment is a strict superset of CI and a test importing anything outside that file passes locally and fails only in CI. Declaring it in `[project.optional-dependencies] dev` does **not** fix it; those jobs never install `dev`. `tests/test_ci_config.py` fails if an import is undeclared or if a workflow re-inlines the list.

## The release smoke test runs outside the checkout

**The release smoke test runs `pytest tests/` against an installed wheel from outside the checkout, with only `tests/` copied.** So a test module that reads *repository* files — `mkdocs.yml`, the capability matrix, the generator script, the workflows — has nothing to read there and must skip via `tests.helpers.repo_checkout_available()`, not fail. This is invisible in ordinary CI and surfaces only when a tag is pushed: `test_docs_site.py` and `test_capability_matrix.py` were both added after v0.18.0, so v0.19.0 was the first release to run them and all 16 failed. Inside a checkout a missing file stays a hard failure — the guard distinguishes "no repository here" from "the repository is broken". Before tagging, set `WHEEL` to the freshly built wheel for this platform and run this from the checkout in a POSIX shell.

```bash
(
  set -e
  smoke=$(mktemp -d)
  uv venv "$smoke/venv"
  py="$smoke/venv/bin/python"
  uv pip install --python "$py" "${WHEEL:?Set WHEEL to the built wheel}" -r requirements-test.txt
  cp -R tests "$smoke/tests"
  unset PYTHONPATH
  cd "$smoke"
  "$py" -c 'import pathlib, xlsxturbo; assert "site-packages" in pathlib.Path(xlsxturbo.__file__).resolve().parts'
  "$py" -m pytest tests/ -q
)
```

## Confirming a release on PyPI

To confirm a release on PyPI, query the version-specific endpoint `https://pypi.org/pypi/xlsxturbo/<version>/json` (authoritative within seconds). The aggregate `https://pypi.org/pypi/xlsxturbo/json` `info.version` field lags several minutes behind (CDN cache) and can still show the previous version; trust the publish job's green status over it.

## Release SBOM dependency graphs

Release SBOMs use the component metadata from cargo-cyclonedx and the normal/build
dependency edges from `cargo tree --locked` for each target, with the wheel's maturin
features. Cargo metadata alone included `rand_core` through a feature activated by
proptest on all five targets. It also reported an extra `rustix -> libc` edge on Linux
even after the development dependencies were removed from a scratch manifest. Check
both component membership and direct edges when changing the generator.

## CI resolves only releases at least 3 days old

Every workflow sets `PIP_UPLOADED_PRIOR_TO: P3D` at the top level, the CI side of
`[tool.uv] exclude-newer = "3 days"`. pip reads a duration there only from 26.1 on:
26.0 rejects `P3D` with an error, and anything older ignores the variable without a
word (measured with pip 25.0: under a 2024-01-01 cutoff it still resolved pip 26.3).
The Python that `actions/setup-python` provides, and every venv made from it, ships
such an older pip. So each job runs `python .github/scripts/pip_bootstrap.py` before
its first `pip install`, and again after `python -m venv`. The script installs the
hash-pinned pip from `requirements-bootstrap.txt` with the variable removed (the old
pip would ignore or reject it, so the pin and hashes carry that one install), then
proves the cutoff works: under `2024-01-01T00:00:00Z` pip must resolve itself to
23.3.2, and the job's own value must parse.

- A Windows step runs in pwsh, which fails a step only on its last command's exit
  code: follow the bootstrap line with `if ($LASTEXITCODE) { exit $LASTEXITCODE }`
  or set `shell: bash`.
- Dependabot's `cooldown: default-days: 3` (pip and cargo) keeps its PRs outside the
  window; without it a PR for a release from that day cannot resolve its own version
  in CI. It also moves the pip pin, hashes included.
- `TestCiResolvesOnlyAgedReleases` in `tests/test_ci_config.py` fails on a workflow
  without the variable, a `pip install` before the bootstrap, an unguarded pwsh
  bootstrap, a pip pin below 26.1 or without hashes, a pip-audit that resolves, and
  a missing cooldown; `TestWorkflowMaturinFloorsMatchTheBuildBackend` fails on a
  maturin pin outside the `[build-system]` range, an inline maturin spec in CI and a
  maturin-action step without the pinned version.
- maturin is the one build tool that does not come through pip in the release:
  `PyO3/maturin-action` downloads a binary from GitHub, and without `maturin-version`
  it takes the newest release in `pyproject.toml`'s range from a manifest it fetches
  at run time from its own `main` branch, whatever SHA the action is pinned to. So
  `requirements-build.txt` pins maturin exactly; the CI jobs install it with
  `-r requirements-build.txt`, and `release-check` reads it and passes `vX.Y.Z` to
  every maturin-action step. The release builds with the maturin CI tested, and
  Dependabot moves the pin.
- pip-audit runs with `--no-deps --disable-pip`. The frozen list is complete, and
  without the flags pip-audit resolves it again in a venv of its own, whose pip
  comes from the runner and ignores the variable.
- For a security fix younger than 3 days, keep `PIP_UPLOADED_PRIOR_TO: P3D`.
  Add a temporary pip constraints file for the affected install. Each active line
  names the package and a direct URL to the patched version's official wheel with
  its PyPI SHA-256, e.g. `name @ https://files.pythonhosted.org/.../name-1.2.3-py3-none-any.whl#sha256=<64 hex digits>`.
  Pass it to the ordinary install with `-c <file>`; include it in each affected job.
  For a build-isolated dependency pass `--build-constraint <file>` as well.
  A direct URL selects only that wheel. pip still resolves every other package and the
  wheel's dependencies under P3D. For platform-specific wheels use disjoint environment
  markers and the corresponding real URLs and hashes. Record the advisory and expiry
  beside the pin, run the affected jobs and the dependency audit, then remove the
  temporary constraint once the patched release is 3 days old. For pip itself update
  the existing exact pin and hashes in `requirements-bootstrap.txt`.

## Building against a crate release inside the 3-day window

The project resolves only releases at least three days old: `pyproject.toml` sets
`[tool.uv] exclude-newer = "3 days"` for the Python side, and on a machine whose Cargo
configuration sets `[registry] global-min-publish-age = "3 days"` (Cargo 1.100 or later),
`cargo update` does not resolve a crate version published less than three days ago and
moves a locked version that young back to an older one. To write and test the code for
such a release before then (done for rust_xlsxwriter 0.103.0 on 2026-11-19), use a
throwaway worktree, never the repo:

1. `git worktree add --detach <scratch>/wt HEAD`, then `git diff HEAD --binary | git -C <scratch>/wt apply`.
2. In the worktree's `Cargo.toml`, raise the requirement to the new version *and* add
   `[patch.crates-io] <crate> = { git = "<repo url>", tag = "v<version>" }`. Without the
   raised requirement cargo prints "patch ... was not used" and keeps the old version,
   because `"0.102.0"` means `^0.102`, which excludes 0.103.
3. `cargo update -p <crate>`, give the worktree its own venv
   (`uv venv`, then `uv pip install -e ".[dev]" -r requirements-test.txt`) and run every gate there.
4. Copy the changed files back except `Cargo.toml`'s `[patch]` block and `Cargo.lock`, and
   check each copy with `cmp`. The repo then fails `cargo build` with "failed to select a
   version" until the window ends, when one `cargo update -p <crate>` takes the registry copy.

   For 0.103.0 the window was not waited out, so that `main` could hold the work with a
   lockfile every clone can build: once the comparison below held,
   `CARGO_RESOLVER_INCOMPATIBLE_PUBLISH_AGE=allow cargo update -p rust_xlsxwriter` took the
   registry copy the same day, and every gate ran again in the repo. That variable overrides
   the minimum publish age for one command.

While the locked release is still inside the window, a plain `cargo update` can
reject it even though locked builds work. Leave the reviewed package locked
and check every other registry package under the usual age rule. For example,
with rust_xlsxwriter 0.106.0, run this from the repository root in Python 3.11+:

```python
import subprocess
import tomllib

with open("Cargo.lock", "rb") as lock:
    packages = tomllib.load(lock)["package"]
others = [
    f"{p['name']}@{p['version']}" for p in packages
    if "source" in p and p["name"] != "rust_xlsxwriter"
]
subprocess.run(["cargo", "update", *others], check=True)
```

Building runs the new crate's code on the building machine early, which is what the window exists
to delay: check first that it has no `build.rs` and no new required dependencies.
Regenerate `THIRD-PARTY-LICENSES.md` after the registry update, not from the worktree:
the git source sorts the crate to another place in its license block, which
`tests/test_third_party_licenses.py` does not see (it compares names and versions) and
`scripts/gen_third_party_licenses.py --check` does. Before the copy-back, compare the
published `.crate` with the tag: its checksum against the index, its
`.cargo_vcs_info.json` commit against the tag, and every file with `cmp`
(`Cargo.toml.orig` against the tag's `Cargo.toml`).

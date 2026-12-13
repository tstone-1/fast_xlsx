# Security Policy

## Supported versions

Security fixes ship in the next release from `main`. The table below lists the
only exceptions for older versions that need a security patch.

| Version | Supported |
|---------|-----------|
| 1.17.x  | Yes -- the current line |
| 1.13.x - 1.16.x | No -- any Python that runs 1.13 through 1.16 also runs 1.17; upgrade |
| 1.12.x  | Security fixes only, while it remains the newest release installable on Python 3.10 |
| 1.1.x - 1.11.x | No -- any Python that runs 1.1 through 1.11 also runs 1.12; upgrade |
| 1.0.x   | Security fixes only, while it remains the newest release installable on a supported Python |
| < 1.0   | No -- upgrade |

The 1.0.x and 1.12.x rows are narrower than they look and exist for one concrete reason
each: 1.1.0 dropped Python 3.9, so a 3.9 interpreter resolves to 1.0.0 and cannot take a
fix shipped on the 1.1 line; 1.13.0 dropped Python 3.10, so a 3.10 interpreter resolves to
1.12.2 and cannot take a fix shipped on the 1.13 line. That is the only situation in which
a 1.0.x or 1.12.x release would be published. If you are on a supported Python, upgrade
rather than relying on them.

Support tracks the released line, not a calendar window. A single maintainer cannot promise
a fixed number of months and honour it, so this says what will actually happen instead.

## Reporting a vulnerability

Please report privately, not as a public issue.

Use GitHub's [private vulnerability reporting](https://github.com/tstone-1/xlsxturbo/security/advisories/new)
on this repository. That opens a draft advisory visible only to the maintainer.

Useful things to include:

- what the vulnerability lets an attacker do
- the version, platform and Python version
- a minimal reproducer -- an input file plus the call that processes it
- whether the input needs to be attacker-controlled, and which parameter carries it

This is a single-maintainer project, so expect an acknowledgement within about a week
rather than within hours. If a fix is warranted it will ship in the next release, with
the advisory published at the same time. Credit is given unless you'd rather not have it.

## Scope

xlsxturbo writes `.xlsx` files. It does not read or parse them, so the classes of
vulnerability that affect spreadsheet *readers* -- formula evaluation, external entity
resolution, macro execution -- mostly do not apply.

What is in scope:

- memory unsafety reachable from Python-level input (a panic is a bug; a segfault or
  memory corruption is a security bug)
- path traversal or unintended file access through an output path, an image path, or
  any other filesystem-touching parameter
- generating a workbook that reliably exploits a consumer -- for example an injected
  formula or hyperlink that a spreadsheet application acts on without user consent
- a supply-chain problem in the release pipeline or in the published wheels

What is not in scope:

- untrusted data landing in cells as data. Values are written as values; if your
  threat model includes a downstream application that evaluates cell contents, treat
  formula-shaped strings the way you would with any writer.
- denial of service through deliberately enormous input. Constant-memory mode exists
  for size; there is no input-size limit and none is planned.
- vulnerabilities in `pandas`, `polars` or `openpyxl` -- report those upstream.

## Dependencies

`cargo audit` and `pip-audit` run on every push and pull request, so a new advisory
against a dependency surfaces on the next CI run rather than at release time. The
shipped wheel declares no runtime Python dependencies; the Rust crates linked into the
extension are recorded in `Cargo.lock` and published as a CycloneDX SBOM with each
release. Wheels carry build provenance attestations from the release workflow.

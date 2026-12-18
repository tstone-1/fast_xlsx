# The documentation site

Moved verbatim from the repository-root `AGENTS.md`, which keeps a one-line index entry for each section. Read the section before working in its area.

### docs/ is published wholesale — mind what is sitting in it

The site build publishes every file under `docs/`, and knows nothing about git; that was true of MkDocs and is true of Zensical. Two tracked-but-internal files (`roadmap-1.0.md`) and two untracked ones (`strategic-recommendations-plan.md`, `reviews/`) are therefore listed in `mkdocs.yml`'s `exclude_docs`, and `tests/test_docs_site.py` asserts that list stays in step with `.gitignore`.

Verified by removing one `exclude_docs` entry: the private planning memo appeared in `site/` and `mkdocs build --strict` still **exited 0**. Strict mode does not cover this. The reliable protection is that deployment happens only from `.github/workflows/docs.yml`, which builds from a clean checkout and so cannot see an untracked file at all — never deploy the site by hand. Measured again with Zensical 0.1.6: with both untracked files present they stayed out of `site/`; with their `exclude_docs` entries removed both were published and `zensical build --strict` exited 0.

### Zensical builds the site

Material for MkDocs reaches end of life on 2027-05-05 (`mkdocs build` with 9.8.2 printed this), so the site moved to its successor, Zensical, in December 2026. Zensical reads the existing `mkdocs.yml`; the only setting added is `theme.variant: classic`. Without it Zensical uses its "modern" variant: Inter and JetBrains Mono instead of Roboto, a Lucide book as logo and other icons. `requirements-docs.txt` pins `zensical` and `pymdown-extensions` exactly; Zensical itself pins `zensical-ui`. Zensical has no output-directory option, so it always builds into `site/`, and it keeps a build cache in `/.cache/` (gitignored).

The move was checked by building the old and the new site from the same commit and comparing all 27 HTML pages. Equal on every page: the article HTML (text, headings and their ids, code blocks with their highlighting, admonitions, tables, links), the navigation and the table of contents after resolving each link against its page, the edit and repository links, the meta description, `canonical`, `prev` and `next`, the palette toggle and the feature list in the page config. The search index has the same 176 entries with the same titles and text, and `sitemap.xml` the same 26 URLs.

What differs, and stays so because no Zensical setting changes it:

- The home page title is `Home - xlsxturbo` instead of `xlsxturbo`: the template drops the page title only for a page it treats as the home page, and Zensical 0.1.6 does not treat `index.md` as one here. Only a template override would change it.
- The footer says "Made with Zensical" and links to zensical.org.
- Zensical's own search replaces the lunr search of Material: it opens as a dialog over the page (a search for "constant memory" in a browser listed 35 results), with other markup around the search box, an index named `search.json` instead of `search/search_index.json`, and a tokenizer that also splits words at underscores, commas, colons, brackets, slashes, quotes and a full stop not followed by a digit. No `sitemap.xml.gz` is written.
- Theme wording: "On this page" instead of "Table of contents", an extra hidden "Navigation" label, and the skip link jumps to `#__skip` instead of the first heading. The Roboto font request adds weight 500.

`--strict` catches more than before. Measured on a copy of the site: a link to a missing page fails both builds; a link to a missing anchor fails Zensical and passed MkDocs; a page that is in no nav and not excluded passes both (MkDocs reported it at INFO level), so `tests/test_docs_site.py` stays the only check for it. `mkdocs build --strict -q` passed a broken link, because `-q` hid the warning that strict mode counts. `zensical serve --strict` is accepted but does nothing ("currently unsupported"); only `zensical build --strict` is a check.

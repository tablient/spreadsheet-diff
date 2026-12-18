# AGENTS.md (Tablient Spreadsheet Diff)

A GitHub Action and CLI (`tablient-diffs`, also `xlsxdiff`) that posts a readable diff of `.xlsx` changes on pull requests, built on the open Cellprose library (PyPI `cellprose`, pinned `>=0.3.0,<0.4`).

## Layout
`src/tablient_diffs/` (code), `tests/`, `action.yml` (the Action), `examples/`, `README.md`.

## Setup and tests
```bash
pip install -e ".[dev]"
pytest -q
```

## Rules
1. **Pull requests only.** Branch from the latest `main`; never push to `main`; never merge your own PR. Keep PRs small with tests.
2. **Secrets and data.** No keys, tokens or real workbooks in the repo, tests or logs. Workbooks and PR content are untrusted input; the optional AI summary must never receive secrets. Use only synthetic fixtures.
3. **Action safety.** Do not widen the Action's token permissions or add network calls without calling it out in the PR. Do not change `action.yml` inputs without updating the README.
4. **Dependencies.** Dependabot is on; run `pip-audit` on dependency changes.
5. **Claims.** No benchmark figure in docs without what it was measured on, what it is compared to, and caveats.
6. **Authorship.** Commits go under the maintainer's identity as instructed; do not invent one or use a noreply address. How a second contributor is credited is still being settled; ask.

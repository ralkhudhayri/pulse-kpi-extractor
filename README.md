# `site` branch — PULSE KPI viewer

This branch holds **only** the static viewer that Cloudflare Pages publishes. It has its
own history on purpose: nothing here touches `main`, so the daily extraction runs and any
work in progress on `main` are unaffected.

- `index.html` — the whole site. No build step, no dependencies.
- Figures are fetched at runtime from `main`:
  `https://raw.githubusercontent.com/ralkhudhayri/pulse-kpi-extractor/main/data/`
  (`latest.json`, `run_report.json`, `kpi_catalog.csv`, `kpi/K-xxx.json`).

Because the data is read live, a new extraction run shows up on the site immediately —
Cloudflare only needs to rebuild when `index.html` itself changes.

Cloudflare Pages settings: production branch `site`, no build command, output directory `/`.

Note: the viewer reads the data over raw.githubusercontent, which only serves **public**
repositories. If `pulse-kpi-extractor` is ever made private, the site needs a different
data route (a Pages Function proxying the GitHub API with a token, or committing the data
into this branch).

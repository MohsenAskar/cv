# CLAUDE.md: interactive CV (static site, GitHub Pages)

## What this is
A dependency-free static page. `index.html` fetches `cv.yaml`, parses it with the vendored `assets/js-yaml.min.js` (`jsyaml.load`), and renders everything client-side. There's no build step.

## Rules
- **Content changes go in `cv.yaml` only.** Never hard-code CV facts in `index.html`.
- **Keep the YAML schema stable:**
  - `profile` (incl. `about` paragraph and `competencies` list), `regions`, `journey` (type: education|work|research; start; end: year|"present"|omitted; optional `short` label for the figure)
  - `research` (type: article|chapter|report|thesis|dataset|protocol|abstract|manuscript; doi or url; year optional for manuscripts)
  - `conferences` (event; optional year, kind: poster|talk|participation, title) and `research_groups` (name, org, optional period), both shown in the Research tab
  - `grants` (year, title, amount), `innovation` (year, title, detail) and `courses` (title, detail: courses taken, not taught), shown in the "Grants & training" tab
  - `ai_portfolio` (intro; highlights: kind, optional year, title, text, optional url)
  - `developing` (skills map, packages, apps, work_apps, work_apps_launcher; an app without `url` renders as a plain card)
  - `teaching` (courses, supervision, platforms)
- **The journey design (owner's choice, Dec 2026):** one compact line (about 345 px tall), with the original 44 px outlined icon circles (cap, briefcase, flask) and faint duration bars. Education sits in a row just above the main work line, with its labels above the icons; research sits in a row below. Every icon has a label (`short` or title, plus years). Time is linear where there's room; crowded stretches get only the extra space neighbouring labels need (see `drawTimeline`), and the axis has no year ticks because every label shows its years. Selecting an icon fills it and shows the description below.
  - Rejected by the owner: a smaller-dot variant, and a tall Gantt chart with one row per milestone (it filled a page).
- **Privacy:** only the work email appears publicly. No phone, home address, personal email or referee details.
- **Work apps:** in Dec 2026 the owner asked to list his NIPH work apps (Hugging Face spaces) under `developing.work_apps`. His CV notes that some are internal and were made accessible temporarily, so check their links still work before publishing.
- **PowerPoint sync** (`tools/sync_pptx.py`, owner's request, Dec 2026): it writes owner edits from `source/Main_CV_updated.pptx` into `cv.yaml`, diffing against `tools/pptx-sync-state.json`, so only items changed in the deck are added, removed or field-updated.
  - It edits `cv.yaml` as text, so keep list items in the current `- key: value` block style, with one item per `- `, for its line-based editor.
  - It must never read the CONTACT or REFERENCES boxes; its privacy check refuses writes that would add phone numbers, personal e-mails or text from those boxes. After a schema change, update its `SECTIONS` table.
- **Escaping:** all text from YAML goes through `esc()` before entering HTML. Keep it that way.
- **Print layout** (`@media print`) must keep working. Tabs expand, interactive bits hide, and contacts move to the header.
- **Ask the owner before pushing** to the public repo.

## Run locally
```bash
python -m http.server 8000   # then open http://localhost:8000 (file:// won't load cv.yaml)
```

## Check after changes
- After editing `cv.yaml` by hand, the sync script's next run still only applies PowerPoint changes. Use `--rebaseline` if the deck and `cv.yaml` were brought in line manually.
- Validate the YAML: `python -c "import yaml; yaml.safe_load(open('cv.yaml'))"`
- Smoke-test in a headless browser (Playwright), at 1280 px and 390 px widths and as an A4 PDF.
  - The page must show no `pageerror`.
  - There should be no 404s: `assets/photo.jpg` is now in place.

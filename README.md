# Mohsen Askar — interactive CV

A one-page interactive CV. **All content lives in `cv.yaml`**, and the page (`index.html`) builds itself from that file.

```
index.html              the page: design and behaviour (no need to touch)
cv.yaml                 ← your content: edit this
assets/photo.jpg        ← add your photo here (square works best)
assets/js-yaml.min.js   YAML reader (MIT licence)
.nojekyll               tells GitHub Pages to serve files as they are
```

---

## 1. Put it online with GitHub Pages (one time, ~5 minutes)

1. Sign in at github.com and create a new repository. Name it `cv` and make it **Public**.
2. On the new repository's page, click **uploading an existing file** (or **Add file → Upload files**).
   Drag in **everything from this folder**, including the `assets` folder and `.nojekyll`, then click **Commit changes**.
   > `.nojekyll` is hidden on Mac and Windows. On a Mac press **Cmd+Shift+.** in Finder to show it. If you can't upload it, the site still works without it.
3. Go to **Settings → Pages**. Under *Build and deployment*, set **Source: Deploy from a branch** and **Branch: `main` / `(root)`**, then click **Save**.
4. After about a minute your CV is live at **https://mohsenaskar.github.io/cv/**.

### Optional: use your own address (cv.mohsenaskar.com)

1. Where you manage the domain `mohsenaskar.com` (the same place you connected it to Google Sites), add a DNS record:
   **Type** `CNAME`, **Name/Host** `cv`, **Value/Target** `mohsenaskar.github.io`
2. In the repository, go to **Settings → Pages → Custom domain**, enter `cv.mohsenaskar.com` and click **Save**. Once the check passes, tick **Enforce HTTPS**.
3. Your Google Sites homepage is not affected.

Finally, point your tinyurl link at the new address and link to it from the CV page on mohsenaskar.com.

---

## 2. Update your CV (any time, from any device)

1. Open `cv.yaml` in the repository on github.com and click the **pencil icon** (Edit).
2. Make your change. To add something, copy an existing entry and change it.
3. Click **Commit changes**. The live site updates in about a minute.

**Example: add a new article.** Paste it at the top of the `research:` list:

```yaml
  - year: 2027
    type: article          # article | chapter | report | thesis | dataset
    title: "Your title: with a colon, so it's in quotes"
    venue: Journal name
    doi: 10.xxxx/xxxxx     # or use   url: https://...
```

**Example: add a journey milestone.**

```yaml
  - type: research         # education | work | research
    start: 2027            # decimals are fine, e.g. 2027.5 = mid-2027
    end: 2028              # a year, "present", or leave out for a one-off event
    title: Visiting researcher
    org: Some University
    text: One sentence about it.
    short: Visiting stay    # optional: shorter label under the icon
```

**Example: add an AI portfolio highlight.** Paste it into `ai_portfolio: highlights:`

```yaml
    - kind: nlp            # model | nlp | llm | tool | package | research | education | teaching | innovation | grant
      year: 2027           # optional
      title: Project name
      text: One line about it.
      url: https://...     # optional
```

**Other lists you can extend the same way:** `conferences`, `research_groups`, `grants`, `innovation`, `courses` (courses you took), `ai_portfolio`, and `developing: work_apps`. To give the T8 app its link, add a `url:` line under it.

**YAML rules that matter**

- Indent with **2 spaces**, never tabs.
- Put text that contains a colon `:` inside `"double quotes"`.
- If the page shows "The CV could not be loaded", the message names the line to fix. Usually it's a tab, a missing space after `-`, or an unquoted colon.

**Photo:** upload a file named exactly `photo.jpg` into `assets/`. To use another name, change `photo:` in `cv.yaml`. If there's no photo, a neat placeholder is shown, and it's left out of the PDF.

**PDF:** the **Download PDF** button opens the print dialog. Choose **Save as PDF**. The print layout is a clean A4 CV with every tab expanded and your contact details at the top.

---

## 3. Preview on your own computer (optional)

Browsers won't load `cv.yaml` if you double-click `index.html`. Run a tiny local server from this folder instead:

```bash
python -m http.server 8000
```

Then open http://localhost:8000

---

## 4. Update the site from your PowerPoint CV (optional)

If you keep `Main_CV_updated.pptx` up to date, `tools/sync_pptx.py` copies your changes into `cv.yaml`. It expects the PowerPoint in the `source` folder next to `cv-site` (or use `--pptx path`).

- **While you edit:** double-click `tools/watch-cv.cmd`. Each time you save the PowerPoint, `cv.yaml` is updated. Close the window to stop.
- **Once, before you publish:** `python tools/sync_pptx.py`
- **Preview only:** `python tools/sync_pptx.py --dry-run` shows the changes without writing them.

What it does:

- An item you add to the slides is added to `cv.yaml`, one you delete is removed, and when you edit one, only the fields you changed are rewritten. Anything you didn't touch keeps its `cv.yaml` wording.
- It covers the profile paragraph, key competencies, the experience and education timeline, publications, reports, abstracts, datasets, theses, conferences, research groups, grants, DOFIs and innovation, courses taken, teaching, supervision, Python packages, web apps, teaching platforms and work apps.
- It never touches what exists only in `cv.yaml`: the AI portfolio, journey descriptions and short labels, links, and so on.
- It never reads your contact details or referees. As a safety net, it refuses to write a change that would add a phone number, a personal e-mail or text from the CONTACT and REFERENCES boxes.
- Before each change it saves the old `cv.yaml` in `tools/backups/`, keeping the last 20.

It remembers what it last saw in `tools/pptx-sync-state.json`. If you've edited `cv.yaml` by hand and want the current PowerPoint to count as already synced, run `python tools/sync_pptx.py --rebaseline`.

New items arrive with the PowerPoint's own wording. Check them in the preview and polish them in `cv.yaml` if needed; the script won't overwrite that wording unless you edit the same item in the PowerPoint again.

**Don't commit the PowerPoint itself** to a public repository: it contains your phone number, address and referees. Only `cv.yaml` needs to be pushed.

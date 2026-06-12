# Web version (GitHub Pages)

This is the browser version of the LinkedIn Post Data Compiler. It does the
exact same thing as the desktop app, but runs **entirely in the visitor's
browser** — no server, and **files never leave the user's computer**.

It works by loading [Pyodide](https://pyodide.org) (a Python runtime compiled to
WebAssembly), installing `openpyxl`, and running the project's real
`core.py` logic. `web/main.js` is just the glue between the web page and that
Python code.

## Files

| File | What it is |
|------|------------|
| `index.html` | The page (UI + styles). |
| `main.js` | Boots Pyodide, runs `core.py`, drives the UI. |
| `core.py` | A copy of `../linkedin_compiler/core.py`. The deploy workflow re-copies the original on every deploy, so it never drifts. |

## Test it locally

A browser won't `fetch()` files over `file://`, so serve the folder over HTTP:

```bat
cd web
python -m http.server 8000
```

Then open <http://localhost:8000>. First load takes a few seconds (it downloads
the Python runtime); after that it's cached.

If you edit `../linkedin_compiler/core.py`, refresh the local copy before
testing:

```bat
copy ..\linkedin_compiler\core.py core.py
```

## Deploy to GitHub Pages

1. Push this repo to GitHub.
2. In the repo, go to **Settings → Pages → Build and deployment** and set
   **Source: GitHub Actions**.
3. The workflow at `.github/workflows/deploy-pages.yml` runs on every push to
   `main` (adjust the branch in that file if yours is named differently). It
   syncs `core.py` and publishes the `web/` folder.
4. Your site goes live at `https://<your-username>.github.io/<repo-name>/`.

You can also trigger a deploy manually from the **Actions** tab
(“Deploy web app to GitHub Pages” → **Run workflow**).

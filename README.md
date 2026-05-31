# LinkedIn Post Data Compiler

A small Windows desktop app that takes the per-post analytics Excel files you
export from LinkedIn, lets you tick exactly which pieces of data you want, and
compiles them all into **one combined spreadsheet** — one row per post.

No more copying numbers between files by hand.

![The app](docs/screenshot.png)

---

## What it does

Each LinkedIn "Post Analytics" export is a workbook with two sheets:

- **PERFORMANCE** — post URL, date, publish time, and metrics (Impressions,
  Members reached, Reactions, Comments, Reposts, Saves, Sends), plus the
  "highlights" (top job title / location / industry for reactions and comments).
- **TOP DEMOGRAPHICS** — ranked audience breakdowns by Company size, Job title,
  Location, Company, Industry, and Seniority, each with a percentage.

The app reads all of that, shows every value as a checkbox, and writes the ones
you pick into a single Excel file with a column per criterion. Numbers come out
as real numbers and percentages are formatted as percentages, so you can sort,
sum, and chart them straight away.

---

## Quick start (Windows)

You need Python installed once. If you don't have it, get it from
<https://www.python.org/downloads/> and **tick "Add python.exe to PATH"** during
setup.

Then just **double-click `Run_Compiler.bat`**. The first run installs the one
dependency automatically and opens the app.

Prefer the command line? From this folder:

```bat
pip install -r requirements.txt
python run.py
```

### How to use the app

1. Click **Add Excel Files…** and select one or many post exports (hold Ctrl to
   multi-select). They appear in the list on the left.
2. *(Optional)* Click a file in the list, then paste that post's **written
   content** into the box at the top right. It's saved per file and becomes a
   **Post Content** column placed right after Post URL. The whole post goes into
   a single, non-wrapping cell (the row won't stretch), so another program can
   read each post's text from one cell.
3. On the right, tick the **criteria** you want. The first few demographic ranks
   are pre-ticked; deeper ranks (#4, #5…) start unticked to keep the first export
   tidy. Use the **Filter** box to find a field fast, and **Select All / None**
   to move in bulk.
4. Click **Export Combined Excel…**, choose a filename, and you're done. The app
   offers to open the folder for you.

---

## Optional: build a standalone .exe

If you'd rather hand the tool to someone who doesn't have Python, run
**`build_exe.bat`** on a Windows machine with Python. It produces a single
double-clickable program at `dist\LinkedInPostCompiler.exe` that needs nothing
else installed.

---

## Project layout

```
linkedin_compiler/
  core.py      # parsing + compiling logic (no GUI — easy to test/reuse)
  app.py       # the desktop window (tkinter)
run.py         # entry point ("python run.py")
Run_Compiler.bat   # double-click launcher for Windows
build_exe.bat      # builds a standalone .exe with PyInstaller
tests/test_core.py # automated tests
sample_data/       # an example LinkedIn export to try it on
```

## Running the tests

```bat
python -m pytest        REM if you have pytest
python tests\test_core.py   REM works without pytest too
```

---

## Notes & troubleshooting

- **"No recognizable data found"** when adding a file usually means it isn't a
  LinkedIn post-analytics export (wrong file, or already edited/re-saved). The
  app skips bad files and tells you which ones — the rest still compile.
- The tool matches the two sheets by name (case-insensitive) and falls back to
  sheet position, so it keeps working if LinkedIn tweaks the labels slightly.
- Field columns follow the natural order of the export and stay consistent
  across posts, so the same demographic rank lines up in every row.

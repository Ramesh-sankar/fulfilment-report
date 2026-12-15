# Fulfilment email generator 

Upload the demand tracker (.xlsx) in the browser, choose a month or a date range, and get the
Outlook-ready fulfilment email. The Python logic (`generate_email.py`) runs **inside the browser**
via [Pyodide](https://pyodide.org), so the tracker is never uploaded to any server.

## Files

| File | Purpose |
|---|---|
| `index.html` | The web page (upload, options, preview, download, copy for Outlook) |
| `generate_email.py` | The report logic. Also still works as a command-line script |
| `.gitignore` | Keeps trackers and generated reports out of the repo |

## Deploy on GitHub Pages

1. Create a repository and push these files to the `main` branch (keep `index.html` and
   `generate_email.py` in the same folder).
2. In the repo go to **Settings → Pages → Build and deployment → Source: Deploy from a branch**,
   choose `main` and `/ (root)`, then Save.
3. After a minute the site is live at `https://<your-user>.github.io/<repo>/`.

## Run it locally

Browsers block the Python file from loading when `index.html` is opened directly from disk, so
serve the folder instead:

```
python -m http.server 8000
```

then open http://localhost:8000.

## Using it

1. Drop the tracker onto the page.
2. Pick **Whole month** (uses the "Action Month" column) or **Date range** (uses the
   "Action date (F/ C/ Hold)" column; the range must stay inside one month).
3. Check the sheet name (default `2026 - Demand Tracker`) and the greeting name.
4. **Generate report**. Then download the HTML, or **Copy for Outlook** and paste into a new message.

The first visit downloads Python and pandas (about 10–20 MB), which the browser caches afterwards.
A large tracker can take 10–30 seconds to process.

## Things to know

- **Privacy.** Processing happens locally, but a GitHub Pages site is public on normal GitHub plans,
  even when the repo is private, so anyone with the link can open the tool (not your data).
  Do not commit tracker files; `.gitignore` blocks them.
- **Internet needed.** Pyodide and pandas load from `cdn.jsdelivr.net` (pinned to v0.26.4 in `index.html`); the Excel reader `openpyxl` is installed from PyPI (`pypi.org`, `files.pythonhosted.org`). A strict company firewall that blocks these will stop the page starting.
- **Changing the logic.** Edit `generate_email.py`, push, and the page picks it up on the next load.
- **Internal movement section.** It shows "Not available yet" until the tracker has a
  `<Mon> FFMT Type - RMG` column for the chosen month (for example `Dec FFMT Type - RMG`).
- **Command line (unchanged):**
  `python generate_email.py --input tracker.xlsx --sheet "2026 - Demand Tracker" --from 2026-12-01 --to 2026-12-10 --greeting Vaikunth --out email.html`
  (needs `pip install pandas openpyxl`).

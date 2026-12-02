# Project Timeline

**Live demo:** <https://arkinasulin.github.io/Dashboard-Demo/>

A static, single-page project timeline built from an Excel workbook. It reads the
`Solutions` and `EPIC n Milestone` sheets and renders:

- one row per solution, with its planned window, computed span, progress and milestone flags;
- click a solution to expand its EPICs as named timeline bars;
- a PI / sprint header (PI 29 starts 19 Oct 2026, 8 two-week sprints per PI);
- a detail drawer for any solution, EPIC or milestone;
- warnings for missing or invalid dates instead of silently drawing a broken bar.

No backend, no build step. Everything runs in the browser.

## Quick start

```powershell
python -m http.server 8000
```

Then open <http://localhost:8000/>.

Opening `index.html` directly (`file://`) will not work because browsers block
`fetch()` for local files.

## Which workbook is shown?

| URL | Data | Use |
|---|---|---|
| `/` | `demo/data.xlsx` | Public demo (sanitized, illustrative feature/progress numbers) |
| `/?data=data.xlsx` | `data.xlsx` | Real workbook at the repo root, for local use |
| `/?data=private/data.xlsx` | `private/data.xlsx` | Real workbook kept outside the public tree |

The real workbook is **gitignored**. Only `demo/data.xlsx` is published. The page
shows a "Demo data" badge when it loads the default demo file.

## Updating the demo

The demo is generated from the real workbook so the public site never ships the
real names, teams or notes:

```powershell
# Put the real workbook at data.xlsx (repo root) or pass --source
python scripts/sanitize.py
```

The script:

- keeps solution names, dates and the timeline shape;
- replaces EPIC/milestone names, teams, task notes, OEM refs and IDs;
- writes only `Solutions` and `EPIC n Milestone` (drops `Notes`, ` Teams`, etc.);
- corrects obvious date typos in the demo copy (target before start, year < 2024);
- writes `demo/data.xlsx`.

The real workbook is left untouched. To use a different source/output:

```powershell
python scripts/sanitize.py --source "C:\path\to\real.xlsx" --out demo/data.xlsx
```

## Configuration

Edit the `CONFIG` block at the top of `app.js`:

```js
piStart: Date.UTC(2026, 9, 19), // Mon 19 Oct 2026
piNumber: 29,                   // PI number for the first sprint
sprintsPerPi: 8,                // sprint labels reset to S1 at each PI
sprintDays: 14,
alarmDays: 14,                  // slips beyond this turn red
```

Changing those values re-derives the whole header. The date range is
computed from the workbook and snapped to sprint boundaries, so it grows or
shrinks automatically.

## Data rules

- **Solution span** = union of the solution's official dates and all its EPIC /
  milestone dates. Every solution bar is the same light blue.
- **Finish** = the latest of the solution's forecast/completion and the last
  EPIC/milestone date (each row uses its forecast/completion when present,
  otherwise its target). Milestones count towards the finish.
- **Ahead of target** (finish before the solution target) paints the unused
  `finish → target` stretch light green.
- **Delayed** (finish after the target) paints `target → finish` amber up to
  `alarmDays` (14 days, one sprint); anything beyond that turns red.
- **Milestones** are attached to the solution (the sheet has no parent-EPIC
  column), placed by target date (forecast/completion when present) and drawn as
  flags: blue = completed on target, green = finished early, amber = late by up
  to 14 days, red = late by more than 14 days, overdue with no completion, or
  invalid, white = not yet due.
- **Moved milestones** keep a dashed ghost tick at the original target and a
  connector/arrow to the forecast/completion date.
- **Hover tooltips** show the target, forecast, movement, status and note;
  clicking still opens the full detail drawer.
- **Missing EPIC start** falls back to the solution start and is marked
  "start inferred".
- **Invalid dates** (target before start, year outside 2024–2032) are excluded
  from the geometry and listed in the footer warning panel.

## Deploying to GitHub Pages

1. Push to `main`.
2. Repository **Settings → Pages → Build and deployment**: source "Deploy from a
   branch", branch `main`, folder `/ (root)`.
3. The site is served at `https://<user>.github.io/<repo>/`.

`index.html` sits at the repo root and the demo workbook is at
`demo/data.xlsx`, so no path configuration is needed.

## Security notes

- This repository is public. Never commit the real workbook, its sheets, or the
  `private/` folder.
- `data.xlsx` and `private/` are in `.gitignore`.
- The previously committed `GD objective and tracking (in progress).xlsx` was
  removed from the branch history. If the repository was ever public with that
  file, treat its contents as exposed and ask GitHub Support to purge cached
  blobs/forks.
- The published demo keeps solution names and dates by design; everything else
  is anonymised. If the dates themselves are sensitive, shift them in
  `scripts/sanitize.py`.

## File map

```
index.html                 markup
styles.css                 layout, timeline, print styles
app.js                     parse -> model -> render -> interactions
vendor/xlsx.full.min.js    SheetJS (vendored)
demo/data.xlsx             sanitized public demo
scripts/sanitize.py        real workbook -> sanitized demo
data.xlsx                  real workbook (gitignored, optional)
```

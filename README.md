# Preacher Schedule

A Google Apps Script web app for the "TEMA & PEMBICARA AOG JAKARTA, JAWA BARAT & BANTEN" sheet:

- **Preachers**: each preacher's schedule by month, with church, service times, theme and conflict badges.
- **Overview**: the year grid (weekends × churches) with conflicts highlighted. Click a cell to edit it.
- **Add schedule**: put a preacher into a church and weekend. Conflicts are checked against the live sheet before saving, and you can still choose "Save anyway".
- **Churches & services**: add a local church and its Friday, Saturday or Sunday services. These times drive the conflict check.
- **Conflicts**: every conflict and warning for a year, with a link to the cell.

Reads the `2025`, `2026` and `2027` tabs. Writes only to `2026` and `2027`. You can change both in `_SETTINGS`.

## Setup (one time)

1. **Convert the file.** The Drive file is an `.xlsx`, and Apps Script can't open .xlsx files. In Drive, open it and use *File → Save as Google Sheets*. From then on, the team edits **that** copy. The old .xlsx won't be updated.
2. In the new Google Sheet, open *Extensions → Apps Script*.
3. Create these files and paste in the contents from `apps-script/`:

   | In Apps Script | From |
   |---|---|
   | `Code.gs` | `apps-script/Code.gs` |
   | `Parser.gs` | `apps-script/Parser.gs` |
   | HTML file `Index` | `apps-script/Index.html` |
   | HTML file `Styles` | `apps-script/Styles.html` |
   | HTML file `App.js` | `apps-script/App.js.html` |
   | `appsscript.json` | `apps-script/appsscript.json` (turn on *Project Settings → Show "appsscript.json"*) |

4. Reload the sheet. A **Preacher Schedule** menu appears. Run *Set up helper tabs* and approve the permissions. This creates:
   - `_CHURCHES`: one row per service: `Church | Region | Day (SAT/SUN/FRI) | Start | End`. It's pre-filled with every church column, but **the service times are blank. Fill them in**, either here or in the app's *Churches & services* tab. A church with no times only gives warnings, never conflicts.
   - `_ALIASES`: suggested name merges (for example `DESSY NATALIA → DESI NATALIA`). **Nothing is merged until you type `YES` in the Approved column.** Some suggestions are wrong (for example `YENNY → HENNY`), so review them.
   - `_SETTINGS`: event keywords, travel buffer, readable and writable years.
5. Open the app with *Preacher Schedule → Open app* (a dialog inside the sheet). Or deploy it as a web app, as described below.

### Sharing with the team

- **Simplest and safest:** share the Google Sheet with the team as editors. Everyone uses *Preacher Schedule → Open app* inside the sheet, and each person acts with their own permissions.
- **Web app link:** *Deploy → New deployment → Web app*. The manifest defaults to "Only myself". If you change it to "Anyone with a Google account", the app still runs as **you**, so **anyone who has the link can write to the sheet**. Only share that link with people you trust.

## How the conflict check works

For each weekend, if a preacher appears at two or more churches:

| Result | When |
|---|---|
| **Conflict** (red) | Two services on the **same day** overlap, or are less than `TRAVEL_BUFFER_MIN` (default 60) minutes apart |
| **Warning** (amber) | Same weekend, but one of the churches has no service times. Or the `DILUAR AOG` note for that weekend mentions the preacher |
| No flag | Different days, or enough time between services |

These are never counted as conflicts:
- event cells (`PPM`, `KKR`, `CONFERENCE`, `NATAL`, `LIVE STREAMING`, `-`, `cancel`…; see `EVENT_KEYWORDS`)
- streamed or online preachers (`(STREAMING)`, `ONLINE`)
- the same text in 4 or more churches on one weekend (a joint service; see `JOINT_SERVICE_MIN_CHURCHES`)

Names are compared after cleanup: case, spaces, `(CONFIRM)`, `✅` and `?` are ignored, and approved aliases are applied.

## Known data issues

- Some `TANGGAL` cells were auto-converted to dates (for example `02-03` became 2 March). The app rebuilds the weekend from day and month, and checks that each weekend starts on a Saturday. All 156 weekends in 2025–2027 currently pass. To stop it from happening again, format the TANGGAL column as *Format → Number → Plain text*.
- Adding a church column (optional, in the church dialog) inserts a column after the last church column. Formulas elsewhere that point at fixed columns may shift.

## Development

Parsing and conflict logic live in `apps-script/Parser.gs`, which has no Apps Script calls, so it can be tested with Node:

```bash
node --test tests/parser.test.js
```

Optionally, run against an export of the real workbook (`[{year, sheetName, gid, values}]`, with date cells as `"d-M"` strings):

```bash
FIXTURE=/path/to/fixture.json node --test tests/parser.test.js
```

Build a standalone preview of the UI with a mocked backend:

```bash
node tools/build-preview.js fixture.json preview.html [churchRows.json]
```

# Preacher Schedule

A Google Apps Script web app for the "TEMA & PEMBICARA AOG JAKARTA, JAWA BARAT & BANTEN" sheet:

- **Preachers**: each preacher's schedule by month, with church, service times, theme and conflict badges.
- **Overview**: the year grid (weekends × churches) with conflicts highlighted. Click a cell to edit it.
- **Add schedule**: put a preacher into a church and weekend. Conflicts are checked against the live sheet before saving, and you can still choose "Save anyway".
- **Churches & services**: add a local church and its Friday, Saturday or Sunday services. These times drive the conflict check.
- **Conflicts**: every conflict and warning for a year, with a link to the cell.
- **Confirmations**: upcoming bookings (default: next 8 weeks) with their status: Pending, Confirmed or Declined. Editors can confirm or decline in one click. You can filter by status and by the preacher's ministry.
- **Notes**: each booking can have a note, such as a theme request or a contact. Only unlocked editors can see it.

Reads the `2025`, `2026` and `2027` tabs. Writes only to `2026` and `2027`. You can change both in `_SETTINGS`.

**Access:** anyone with the link can **view**. Adding or editing needs the **editor password**. Every change is recorded in the `_LOG` tab with the name the editor typed when unlocking.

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
   - `_SETTINGS`: event keywords, travel buffer, readable and writable years, `MINISTRIES` (the choices in the ministry picker) and `CONFIRM_WINDOW_WEEKS`.
   - `_PREACHERS`: `Name | Ministry`. Leave Ministry blank for your own ministry's preachers. Set it (Family, Young Adult, …) for invited preachers. You can also set it from the app.

   **Already set up from an earlier version?** Re-run *Set up helper tabs*. It adds `_PREACHERS` and the new settings, and leaves your existing tabs alone.
5. Run *Preacher Schedule → Set editor password* (at least 8 characters). **Until a password is set, nobody can edit in the app.**
6. Deploy: *Deploy → New deployment → Web app*, with *Execute as: Me* and *Who has access: Anyone*. Share the web app URL.

### Add to phone (home-screen launcher)

`docs/` holds a small installable page served by GitHub Pages at **https://rommychristensen.github.io/preacher_schedule/**. It shows the web app full-screen, with its own icon and name, so it opens like an app from the home screen.

1. **Set the app URL once.** Put the web app URL (ends in `/exec`) into `docs/config.js`:
   ```js
   window.EXEC_URL = 'https://script.google.com/macros/s/…/exec';
   ```
   Until then, the launcher shows "Launcher not set up yet".
2. **Keep that URL stable.** When you paste new code, update with *Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy*. *New deployment* creates a different URL, and the launcher breaks until `config.js` is updated.
3. **Install on a phone.** The app's sidebar has **Add to phone**, with the link and these steps:
   - iPhone: open the link in **Safari**, then Share → *Add to Home Screen*. Other iPhone browsers can't add it properly.
   - Android: open the link in **Chrome**, then ⋮ → *Install app* or *Add to Home screen*.

Limits:
- **The app now allows being shown inside other pages.** This is `XFrameOptionsMode.ALLOWALL` in `doGet`, and the launcher needs it. Any website could embed the app. Nothing private is exposed (notes still need the password), but **only type the editor password in the launcher or the real web app link**.
- **Who has access must stay *Anyone*.** Google's sign-in page refuses to load inside the launcher.
- It needs internet. Offline, it shows an "offline" screen and reconnects by itself when the connection comes back.
- Editors unlock again each time they open it, the same as in a browser tab.
- **Pages is served from the branch `claude/ecstatic-heisenberg-82u6s8`, folder `/docs`.** If you merge into `main`, switch *Settings → Pages → Source* to `main`.
- Because `config.js` is in a public repo, the `/exec` link is public too. The schedule is view-only for everyone already, so this changes nothing unless you wanted the link kept within the team.

**Check it once on a real phone:**
1. Open the launcher link. The schedule should appear, with no "not set up" message.
2. Add it to the home screen. The icon should be the black "P" with a blue dot, and it should open without the browser bar.
3. Unlock and save a small change. It should save the same as in the browser.

### Password and access: how it works and its limits

- The password is checked **on the server**. It's stored only as a salted SHA-256 hash in Script Properties, never in the page.
- Unlocking gives a session that lasts up to 6 hours. *Lock* in the sidebar ends it early.
- *Preacher Schedule → Sign out all editors* ends every session. Changing the password does the same.
- After 10 wrong passwords in 15 minutes, login is blocked for everyone for 15 minutes. This is shared, so someone guessing on purpose can also lock out real editors for that time.
- **It's one shared password.** Anyone who knows it can edit, and the name in `_LOG` is whatever they typed. Change the password whenever someone leaves the team.
- **Keep the Google Sheet itself restricted** (*Share → General access → Restricted*). The app's password doesn't protect the sheet. If the sheet is shared as "anyone with the link can edit", people can bypass the app entirely.
- The schedule (names, churches, dates) is public to anyone with the web app link.
- Setup, password and sign-out actions only run from the spreadsheet menu. The web app can't trigger them.

## Notes and confirmation status

Both are stored in the **Google Sheets cell note** of the booking cell, so the cell itself holds only the name. The app writes the note in this format:

```
Status: Confirmed
For: LUKE WATERS
Note: bring own band; contact Kak Ricky
Updated: Rommy · 2026-12-06 14:03
```

- **No note means Pending.** A note typed by hand without these keys is shown as note text, with status Pending. The app never deletes it.
- **`For:` protects against a name change made in the sheet.** If someone retypes the name in the sheet, the old note stays on the cell. The app sees that `For:` no longer matches and shows **Pending (name changed)**, so the old confirmation is not carried over to the new person.
- **Replacing a preacher in the app resets the status to Pending.** The note text is kept. *Clear cell* removes both the name and the note.
- **Declined bookings are left out of the conflict check.** They appear under *Confirmations → Declined* until someone is booked in their place.
- **Privacy:** status and ministry are public. Note text is sent only to unlocked editors. But in the Google Sheet itself, anyone who can open the sheet can read every note by hovering, which is one more reason to keep the sheet restricted.
- Old `(CONFIRM)` and `✅` markers in names are **ignored** for status, because they weren't used consistently.

### Optional cleanup: move inline notes into cell notes

*Preacher Schedule → Move inline notes into cell notes…* finds names in the writable years (`2026`, `2027`) that have text after the name, such as `FRENDY JUWONO (GENZ & THE BIBLE)`, `She Sonia ✅` or `NAME?`.
- It moves the extra text into the cell note and leaves only the clean name in the cell.
- It shows the number of cells (about 49 at the time of writing) and asks before writing anything.
- It logs every change to `_LOG`.
- `(STREAMING)`, `ONLINE` and event cells are left unchanged, because the conflict check relies on them.
- It is safe to skip. The app already ignores those suffixes when matching names.

### Check it on the real sheet (3 steps)

The cell note read and write could only be tested against a mock here, so check it once on the real sheet:
1. In the app, unlock, open a 2027 cell, set it to **Confirmed**, add a note and save.
2. In the Google Sheet, hover that cell. The note should show `Status: Confirmed`, `For: …` and your note.
3. Change the name in that cell directly in the sheet, then click *Refresh data* in the app. The booking should show **Pending (name changed)**.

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

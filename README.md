# mythicheatsheet
## Automatic updates (GitHub Actions)

`.github/workflows/sync_portal.yml` checks the FAST LHR student forms page and your
university Gmail inbox every 2 hours (and on manual dispatch), rebuilds `data.js`, and
pushes to `main` when something changed. Netlify then redeploys automatically.

### One-time setup

Add these repository secrets under **Settings → Secrets and variables → Actions**:

| Secret | Value |
| --- | --- |
| `GMAIL_USER` | The inbox address that receives datesheet emails, e.g. `l242541@lhr.nu.edu.pk` |
| `GMAIL_APP_PW` | A 16-character Google **App Password** (requires 2-Step Verification) |

Create the App Password at <https://myaccount.google.com/apppasswords> (sign in with the
university account). App Passwords only work if IMAP is enabled and the Workspace admin
allows them — if the university account blocks them, ask IT for IMAP access or switch the
fetcher to the Gmail API with an OAuth refresh token instead.

Notes:

- The workflow only builds when BOTH a timetable `.xlsx` and a datesheet `.xlsx` are found;
  otherwise it skips safely and leaves `data.js` untouched.
- `update_site.py` exits non-zero when zero valid rows are parsed, so a changed sheet
  layout never wipes the site.
- Raw downloads (`tt_*.xlsx`, `ds_*.xlsx`) are gitignored and never committed.
- Google Sheets / Drive timetable links on the student forms page are converted to direct
  `.xlsx` exports automatically; PDF/Word links are skipped with a warning.

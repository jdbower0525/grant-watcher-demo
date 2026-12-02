# Grant Watcher (demo)

A proof of concept that checks a list of grant program pages and Grants.gov every
morning, then publishes a one-page digest of what's new.

**The client names in this demo are placeholders (Client A–F).** The programs and links are
real, public funding opportunities.

- **Website:** the GitHub Pages site for this repository
  (`https://<your-username>.github.io/<repository-name>/`). It lists every past run with its
  headline numbers, opens any digest in the page, and shows live run status with a link to
  start a new run on GitHub.

## How it works

A GitHub Actions workflow (`.github/workflows/grant-watcher.yml`) runs `grant_watcher.py`
once a day. The script:

1. Reads every program link from `Demo_Grant_Opportunity_Tracking.xlsx`.
2. Searches the Grants.gov API for new federal notices that match the keywords in `config.json`.
3. Watches specific federal programs by Assistance Listing number (`program_watch` in
   `config.json`). This is for agency websites that block automated visits.
4. Compares each page with the copy saved on the previous run and flags changes that mention
   deadlines, RFPs, new fiscal years and so on.

`build_site.py` builds the website from `site-src/` (the landing page) and `reports/`
(every digest). It also writes `runs.json`, the list of runs the landing page reads.
Changes to the landing page are published by `.github/workflows/publish-site.yml`
without running the watcher.

The `state` folder is the script's memory between runs. The workflow commits it back to the
repository after each run. `reports` holds every digest.

## Running it by hand

Open the **Actions** tab, choose **Grant Watcher**, then **Run workflow**.

## Email (optional)

Add these under **Settings → Secrets and variables → Actions**. Without them the
digest is only published to the website.

| Secret | Value |
|---|---|
| `GRANT_WATCHER_EMAIL_PASSWORD` | a Gmail app password |
| `GRANT_WATCHER_EMAIL_FROM` | the Gmail address that app password belongs to |
| `GRANT_WATCHER_EMAIL_TO` | where to send the digest (comma-separated for several) |

## Notes

- The first run saves a baseline copy of every page. Page changes are reported from the
  second run onward.
- Some websites block visits from cloud servers. Those pages show up under
  "Pages that couldn't be checked".
- GitHub disables scheduled workflows in public repositories after 60 days without
  activity. The daily commits should keep it active. If it stops, re-enable it on the Actions tab.

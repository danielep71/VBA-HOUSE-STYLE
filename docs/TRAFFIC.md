# 📈 Traffic history

GitHub keeps repository traffic for 14 days only. The **Daily traffic export**
workflow (`.github/workflows/daily-traffic.yml`) keeps a longer history.

## ⚙️ What it does

The workflow runs daily at 06:00 UTC and on manual dispatch, from the default
branch only. It reads GitHub's traffic API and appends the snapshot to CSV
files under `data/` on the orphan `traffic-history` branch, which the first run
creates:

| File | Content |
| --- | --- |
| `data/traffic.csv` | One row per day: 14-day views and clones, stars, forks, watchers, open issues |
| `data/traffic_daily.csv` | Daily views and clones, with unique counts |
| `data/referrers.csv` | Top referrers of each snapshot |
| `data/popular_paths.csv` | Popular paths of each snapshot |
| `data/badges/*.json` | shields.io endpoints for the README badges: `clones`, `visitors` (14 days), `visits` |

The data is the aggregate traffic GitHub already shows to repository admins;
it identifies no visitor. The `traffic-history` branch is public, like the
repository.

A separate alert job opens an issue, assigned and labelled **P3**, on a views
spike, a new star or fork, or a new referrer with at least five views. Clone
counts stay in the history and the badges but never trigger an alert alone.
An alert issue has no milestone and no schedule: it is operational analytics,
not development work, and is closed once reviewed.

## 🔐 Permissions and credentials

- The workflow token defaults to `contents: read`. Only the traffic job gets
  `contents: write`, to push to `traffic-history`; only the alert job gets
  `issues: write`. The alert job reads the collected CSVs from an artifact,
  with no checkout, no environment and no App credentials.
- The traffic API uses a short-lived GitHub App installation token scoped to
  this repository and `Administration: read`. Only **Create the traffic App
  token** receives the private key; only **Fetch GitHub traffic API data**
  receives the token. The preflight sees only whether the key is set. The
  token is revoked at job completion; there is no personal-token fallback.
- The checkout keeps no credentials: the workflow token reaches git only in the
  push to `traffic-history`, as a masked header on that one command.
- This is analytics, not CI: it runs only the inline collection scripts, never
  repository code. Every Action is pinned to a full commit SHA.

API calls have five bounded retries, a 300-second retry window and a 60-second
request timeout; every response must succeed and validate before the history is
pushed. A rejected push fetches the remote branch and rebuilds the CSVs from
the same snapshot, at most three times. A newer remote snapshot wins. There is
no force push.

## 🛠️ App setup

The owner performs these steps, for a new App, a new key or a re-installation:

1. In **Settings → Developer settings → GitHub Apps**, create or reuse the
   dedicated traffic App, with its webhook disabled and only **Administration:
   Read-only** (plus GitHub's mandatory Metadata read). Install it on
   **VBA-HOUSE-STYLE**, selecting only the intended repositories.
2. Generate a private key. In **Repository Settings → Environments**, create
   the environment `analytics` with a deployment branch rule that allows only
   `main`. Add the environment **variable** `TRAFFIC_APP_CLIENT_ID` with the
   App's Client ID and the environment **secret** `TRAFFIC_APP_PRIVATE_KEY`
   with the complete PEM. Do not use repository secrets. Delete the downloaded
   key once it is saved; never attach it to a pull request or a chat.
3. The schedule runs from `main`: a change to the workflow on a release branch
   is not active until it is integrated.
4. Run **Actions → Daily traffic export → Run workflow** on `main`. Check the
   configuration, token, fetch and push steps, then check the new commit on
   `traffic-history`.

A missing variable or secret fails with an error that names the `analytics`
environment. A token failure means a wrong Client ID, key or installation. A
403 or 404 from the fetch means the App is not installed on this repository or
lacks Administration read. Fix the configuration and run the workflow again;
data older than 14 days cannot be recovered.

## 🔑 Private-key rotation

Rotate the key every 90 days, at once on suspected exposure, or when someone
other than the owner changes the workflow: generate a new key, replace
`TRAFFIC_APP_PRIVATE_KEY` in **analytics**, run the workflow on `main`, check
the data commit, then delete the old key in the App settings. Revoke a
compromised key immediately, without waiting for the check.

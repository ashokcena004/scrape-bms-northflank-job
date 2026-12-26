# Northflank scraper job

This is a standalone, Firebase-only deployment copy of `friendly_package`.
It has no local virtual environment, `.env`, generated reports, or ZIP archive.
Do not copy credentials into this folder.

## Run inputs

The job is non-interactive:

- `MOVIE_SLUG` is required and must be a key or matching movie name from
  `data/movie_config.json` (for example, `jailer-2`).
- `SHOW_DATE` is optional. Set one or more `YYYY-MM-DD` dates, comma-separated.
  If omitted, the job uses today's date in India Standard Time.
- `FIREBASE_DATABASE_URL` and `FIREBASE_CREDENTIALS` are needed to publish to
  Firebase. Store them as Northflank runtime secrets. `FIREBASE_CREDENTIALS`
  is the complete service-account JSON string, not a checked-in file.
- `BMS_ENCRYPTION_KEY` is only required if `USE_PHYSICAL_MAP_BMS` is enabled;
  store it as a Northflank secret, never in this repository.
- `INR_TO_USD` is optional and only used for the portal refresh.

## Deploy as a Northflank job

1. Push this repository to a Git host visible to Northflank.
2. In Northflank, create a **Job** from that repository and use the root
   Dockerfile. This is a one-off job, not a continuously running service.
3. Add `MOVIE_SLUG`, `FIREBASE_DATABASE_URL`, and `FIREBASE_CREDENTIALS` as
   runtime variables/secrets. Leave `SHOW_DATE` unset to default to the current
   India date. A Cloudflare trigger can override the movie and date per run.
4. Start one run manually and check its logs and Firebase output before
   automating it. Set the job time limit to 600 seconds and avoid concurrent
   runs.

BookMyShow runs with two workers. On 429 responses it honors `Retry-After`, or
uses 15- and 30-second backoffs, with at most two retries. On 403 it pauses BMS
requests for 60 seconds and retries once; if still blocked, that city is
skipped and reported in the logs. District behavior is unchanged.

The job does not write local report files or keep a local previous-run cache.
Each run publishes its current scrape to Firebase; it therefore does not do
the original same-day cumulative merge against a prior local report. Firebase
active/advance pointers and analytics publication remain enabled. After a
successful upload, the optional portal refresh still runs when `INR_TO_USD`
is configured.

## Trigger it from Cloudflare Wrangler

The `cloudflare_worker` folder contains a Worker that starts this Northflank
job through Northflank's Run Job API. The Worker computes the current India
date and passes it, along with `MOVIE_SLUG`, as per-run environment overrides.
The Northflank job should be a manual job (do not also enable its own cron).
For a manual Northflank run, set `MOVIE_SLUG`/`SHOW_DATE` on the job itself.
The Worker uses `MOVIE-SLUG`/`SHOW-DATE` overrides because the Run Job API
accepts hyphens in per-run environment keys; the scraper recognizes both forms.

1. In `cloudflare_worker/wrangler.toml`, replace the project/job ID placeholders
   and set `MOVIE_SLUG` to a key in `data/movie_config.json`.
2. Choose one Worker cron:
   - Hourly: `0 * * * *` (the included default).
   - Every 30 minutes: `*/30 * * * *`.
   Cloudflare cron expressions are in UTC.
3. From the `cloudflare_worker` directory, create a Wrangler secret for a
   Northflank API token with permission to run this project job:

   ```powershell
   npx wrangler secret put NORTHFLANK_API_TOKEN
   ```

   Deploy the Worker:

   ```powershell
   npx wrangler deploy
   ```

4. Optionally set `TRIGGER_SECRET` with `npx wrangler secret put TRIGGER_SECRET`
   to enable an authenticated `POST /trigger` for manual runs. The scheduled
   trigger does not need this secret.

Northflank API tokens are powerful: use a team-scoped token with only the
required run-job permission, and keep it in Wrangler's secret store. A run is
triggered every 30 or 60 minutes, not held open; configure the Northflank job's
time limit with headroom and check run logs after the first scheduled
invocation.

## Free-tier cost note

Northflank's current Sandbox pricing advertises up to $20/month of resource
usage, including two jobs, and requires a valid payment method. At the listed
0.5-vCPU/1-GB rates, a five-minute run every hour is about 60 compute hours
per 30-day month (roughly $1.50); every 30 minutes is about 120 hours (roughly
$3.00). These are estimates before any other usage or policy changes; check
[Northflank pricing](https://northflank.com/pricing) before enabling a schedule.

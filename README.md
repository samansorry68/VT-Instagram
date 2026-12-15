# V.T Instagram Extractor 1.0

A Persian RTL Flask dashboard for authorized Instagram professional-account comment collection, batch processing, persistent user records, shared-commenter comparisons, local Persian comment analysis, Excel export, Telegram reports, and monitoring snapshots.

## Important platform limits
- The official Instagram API supports reading comments on media owned by an authorized Instagram professional account with the required Meta app permissions.
- The API does not provide a general endpoint to enumerate follower lists for arbitrary Instagram accounts. This app does not scrape follower lists or bypass access controls.
- Batch extraction resolves links only against media returned by the connected professional account's /media endpoint.
- Owner-authorized CSV/JSON exports can be imported into the user database.

## Environment variables
Set SECRET_KEY, ADMIN_PASSWORD, DATABASE_PATH, META_ACCESS_TOKEN, META_IG_USER_ID, and optionally META_IG_USERNAME, META_GRAPH_VERSION, TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID, CRON_SECRET in the hosting dashboard.

## Run locally
Install requirements with `pip install -r requirements.txt`, set environment variables, then run `python app.py`. Open http://127.0.0.1:8080.

## Render persistence and monitoring
SQLite must be stored on a persistent disk (for example /var/data/vt_instagram.db) or migrated to managed PostgreSQL. The existing Render free web service does not provide durable local disk by default, so data may be lost after redeploy/restart unless persistence is configured. For scheduled monitoring, configure a Render Cron Job to POST to /api/cron/monitor with header X-Cron-Secret equal to CRON_SECRET.

## Implemented
- Batch extraction of up to 30 owned-media links per request; up to 1,000 comments per post, subject to API access and pagination.
- SQLite storage for posts, comments, users, snapshots, operations, and projects.
- Deduplication by comment ID and username.
- Shared users across selected post IDs.
- Local Persian sentiment heuristic, top commenters, and frequent words.
- CSV/JSON import for authorized data.
- Excel exports for comments and users.
- Telegram connection test and summary report.
- Manual monitoring and a secret-protected scheduled monitoring endpoint.

## Not included yet
- Meta OAuth onboarding and App Review workflow; Meta credentials must be provisioned by the administrator.
- Arbitrary public-profile follower extraction (not available through the official API).
- PDF export, durable job queue with live progress, and full multi-user administration.

# Avant Mail Portal

Internal web portal for Avant Real Estate (CRE brokerage, Pomona CA). Brokers
upload a contact list, write one email with merge fields, attach flyers, and
the portal sends one personalized email per contact from the broker's real
Microsoft 365 mailbox via the Graph API — so replies land in their inbox and
copies appear in Sent Items.

## Stack & layout

- Single-file Flask app: `app.py` (~1,100 lines). No JS framework — Jinja
  templates in `templates/`, one stylesheet in `static/style.css`.
- SQLite in `data/portal.db` (WAL mode). `data/` is created at boot and is
  disposable in dev.
- Background sender: one daemon thread (`worker_loop`) started at import.
  It paces sends (RATE_PER_MINUTE), enforces DAILY_SEND_CAP, promotes
  scheduled campaigns, and auto-scans the inbox for replies.
- Microsoft Graph, client-credentials flow (MSAL). Permissions: `Mail.Send`
  (send) and `Mail.Read` (reply/bounce detection). Config in `.env`.

## Running it

```
pip install -r requirements.txt
cp .env.example .env       # first time only
python app.py              # http://localhost:8080, password from .env
```

- **`DRY_RUN=true` (the default) simulates sends — no Graph calls, no email.**
  Keep it true for all development. Only flip to false with real Azure
  credentials in `.env` when actually deploying.
- `.env` holds secrets. Never commit it; never print its values.

## Key concepts

- Campaign lifecycle: draft → (scheduled) → sending → paused/completed/cancelled.
  Status lives on the `campaigns` row; the worker picks up `sending` rows.
- Recipients each get a `token` (uuid hex) used by the tracking endpoints
  `/t/<token>.gif` (open pixel) and `/c/<token>?u=` (click redirect). These
  two routes plus `/f/<token>/<name>` (see below), `/login`, `/healthz`,
  `/static/` are the ONLY unauthenticated routes — keep it that way.
- "Send as download links" (`campaigns.files_as_links`): files aren't
  attached; `file_links_html()` puts `/f/<attachments.public_token>/<name>`
  links in the body, served publicly by `public_file()`. Exists because big
  attachments need Mail.ReadWrite (draft flow) while links need only
  Mail.Send. Needs `PUBLIC_URL`. Files of sent campaigns must stay on disk or
  the links in recipients' inboxes die.
- Tracking only activates when `PUBLIC_URL` is set (recipients' mail apps
  must reach it from the internet, e.g. via Cloudflare Tunnel). Previews and
  test sends must never include tracking (`with_tracking=False`).
- Suppression list (`suppression` table) is checked at parse time AND again at
  send time. Bounces and "unsubscribe" replies are auto-added by
  `apply_inbox_messages()` — that function is pure over Graph message dicts so
  it can be tested without a mailbox.
- Editing / removing campaigns: `/campaigns/<id>/edit` works for draft,
  scheduled and paused campaigns (reuses `new_campaign.html` with `editing`)
  and bumps `updated_at`, which is part of the worker's attachment-cache key.
  Contacts can't be edited. `delete_campaign()` hard-deletes only if nothing
  was sent; otherwise it just sets `archived_at` (hidden from the dashboard),
  because recipients still hold `/c/` and `/f/` links and "unsubscribe"
  replies must still be matched. Don't make it hard-delete sent campaigns.
- Contact groups: `contact_groups` + `contacts` (UNIQUE(group_id, email));
  uploads merge idempotently.
- Merge fields: `{{FirstName}}`, `{{Name}}`, `{{Company}}`, `{{Email}}` via
  `personalize()`. Plain-text bodies go through `plain_to_html()` (bullets,
  autolinked URLs). The compose page uses a rich-text editor (contenteditable
  + execCommand, inline JS in `new_campaign.html`) that submits HTML with
  `is_html=1`; follow-up bodies are still plain text.
- Saved templates: `templates` table (name UNIQUE), managed at `/templates`,
  loaded/saved from the compose form.
- `TEST_SEND_REAL=true` (with Graph creds) makes "Send yourself a test"
  deliver real email while DRY_RUN keeps campaigns simulated — this is how
  demos let users see real emails safely.
- Multi-user: `PORTAL_USERS="Name|mailbox|password;..."` gives individual
  logins; campaigns/follow-ups are stamped with `sender_email`/`sender_name`
  and the worker, test sends, and reply scanning all use the campaign's own
  sender (empty = fall back to SENDER_EMAIL). Unset PORTAL_USERS = legacy
  single-password mode; keep that path working.
- Maintenance runs in the worker's idle branch once a day
  (`_daily_maintenance`): backup zip to `data/backups/` (keep 7) + PRAGMA
  quick_check. `make_backup()` is also called by `/backup.zip` — both paths
  go through `_backup_lock`. Failures surface as banners via
  `_integrity_error` / `_backup_error` (module globals — fine because
  gunicorn runs exactly 1 worker process; that's also why render.yaml must
  keep `--workers 1`, more workers would double-send campaigns).
- `/healthz` reads two tables on purpose (catches "live but DB broken");
  friendly 404/500 pages render `templates/error.html`.

## Gotchas learned the hard way

- DB access is ONLY via the `db()` context manager (commit/rollback/close,
  busy_timeout). Never hold a connection across `time.sleep()` — that caused
  "database is locked" errors. WAL is set once at startup in `_init_wal()`.
- When restarting the dev server, kill the old process first or the new one
  dies on the busy port while the stale one keeps serving old code
  (`fuser -k 8080/tcp` or kill by PID — beware `pkill -f app.py` matching
  your own shell).
- Graph's simple `sendMail` caps the whole request at ~4 MB. Messages whose
  body+attachments exceed `GRAPH_SIMPLE_MAX` (2.5 MB) automatically use the
  draft-message + upload-session flow (`_send_via_graph_large`), so the portal
  allows up to `MAX_ATTACH_BYTES` (15 MB) of attachments per email. Link mode
  allows `MAX_LINK_BYTES` (100 MB); `MAX_CONTENT_LENGTH` (110 MB) and Caddy's
  `request_body max_size` (110MB, deploy/Caddyfile) must stay at least that.
- Pasted images arrive from the composer as `data:` URIs in the HTML body.
  Mail clients won't render those — `extract_inline_images()` converts them to
  `cid:`-referenced inline attachments at send time (worker AND test send).
  Previews keep the data: URIs (browsers render them fine).
- Werkzeug ≥2.3 caps non-file multipart form fields at 500 KB by default
  (`max_form_memory_size`) — separate from `MAX_CONTENT_LENGTH`. Pasted
  images make the `body` field huge, which 413'd the compose form until
  `MAX_FORM_MEMORY_SIZE` was raised to 32 MB. It limits non-file fields only;
  `MAX_CONTENT_LENGTH` (whole request, files included) is the larger one.
  The friendly 413 page is `too_large()`.
- `attachments.stored_path` used to be an absolute path, so a backup restored
  on a different host (Render → VPS, 2026-09-21) pointed at files that
  weren't there and the worker silently paused every campaign with a flyer.
  Always open attachments via `attachment_file_path()` (falls back to
  `data/attachments/<campaign_id>/<filename>`); new rows store a
  DATA_DIR-relative path.
- Inbox scanning is per mailbox with a saved cursor (`scan_state`), walking
  oldest → newest (`scan_mailbox()`). Graph's `/messages` spans ALL folders,
  including the Sent Items copy of every campaign email — the old "newest 300
  since launch" scan lost opt-out replies under those copies (Dec 2026, people
  who asked to be removed kept getting mail). Don't reintroduce a page cap
  that drops messages; a budget may only pause the walk. Deleting a
  `scan_state` row makes the next scan re-read that mailbox's whole history.
- Exchange Online limits: ~30 msgs/min, 10k recipients/day per mailbox —
  RATE_PER_MINUTE and DAILY_SEND_CAP must stay under those.

## Testing conventions

End-to-end tests are curl against a dry-run server (see README §10 for
troubleshooting). Typical smoke test: login → upload contacts to a group →
create campaign from group → launch → poll `status.json` → hit `/t/` and `/c/`
with recipient tokens → feed fake message dicts to `apply_inbox_messages()` →
create a follow-up and confirm it targets only non-repliers.

## House rules

- CAN-SPAM: every email carries the physical-address footer and an
  unsubscribe path. Don't remove or default-off the footer.
- Don't add features that mass-email people who unsubscribed or bounced —
  filters in `create_followup()` and the worker's send-time suppression check
  are load-bearing compliance code.
- Keep the UI in the existing style (pine/parcel-yellow palette, Archivo +
  IBM Plex Mono) — templates share `base.html`.

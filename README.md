# SRL Time Tracker

A tiny, self-hosted time tracker built around Zimmerman's **Self-Regulated
Learning (SRL)** cycle. Three phases, three screens:

| Screen | SRL phase | What you do |
|---|---|---|
| **Plan** | Forethought | Set target minutes per category for the coming week |
| **Track** | Performance / self-observation | Toggle a timer on/off to record where your time goes |
| **Reflect** | Self-reflection | See planned vs. actual time, write a short memory note |

## Why it's unusual

This whole app is **two files** and uses **only Python's standard library**.

- No `pip install`. No Node. No framework. No build step.
- `app.py` is a self-contained `http.server`-based backend: it serves the
  page, exposes a small JSON API, stores data in SQLite, and even writes
  `.xlsx` files by hand (an xlsx is just a zip of XML — no openpyxl/pandas).
- `index.html` is a single-page vanilla-JS frontend. No CDN, no bundler.

If you can run `python3`, you can run this.

## Quick start

```bash
python3 app.py
```

Then open **http://localhost:8765**.

Data is written to `./data/srl.db` (SQLite) and `./data/mastered-time-log.xlsx`
(regenerated on every save), both next to `app.py`.

## Docker deploy

```bash
docker compose up -d --build
```

This builds the image and starts the container on port `8765`, with
`restart: unless-stopped` so it survives reboots. The `./data` folder on your
host is mounted into the container at `/app/data` — that's where the real
SQLite database and Excel export live, so rebuilding or replacing the
container never touches your data.

Edit `TZ` in `docker-compose.yml` to your own timezone before deploying (it
ships set to `Europe/Stockholm` — see the comment inline). This matters
because the app computes ISO weeks (Monday-start) in local time.

See [DEPLOYMENT.md](DEPLOYMENT.md) for a generic guide to deploying this on
any Docker host — NAS, VPS, home server, etc.

## The data model

Everything lives in one SQLite database, `data/srl.db`:

- **`categories`** — name, sort order, active flag
- **`sessions`** — one row per tracked session: category, start/end time,
  duration, an optional intention, an optional note, the local date and ISO
  week it belongs to
- **`plans`** — target minutes per category per ISO week
- **`reflections`** — one short free-text note per ISO week

On every save, the app also rewrites `data/mastered-time-log.xlsx`
(downloadable from the app at `/download`) with two sheets, both in **tidy
long format**:

- **Sessions** — the raw session log, one row per session
- **Weekly Plan vs Actual** — one row per week × category, with planned
  minutes, actual minutes, delta, percent achieved, a status label, the
  weekly reflection note, and an `ALL (week total)` summary row per week

The tidy long format is deliberate: it's easy for a human to read in Excel,
and just as easy for an AI agent to parse and reason over when you ask it to
help you reflect on how you're actually spending your time.

## Screenshots

_Coming soon — placeholders below, to be replaced._

![Track screen](docs/screenshots/track.png)
![Plan screen](docs/screenshots/plan.png)
![Reflect screen](docs/screenshots/reflect.png)

## ⚠️ Security warning

**This app has no authentication.** Anyone who can reach the port can read
and edit all data. It is designed to run on:

- a trusted local network (home LAN), or
- a private [Tailscale](https://tailscale.com) tailnet (or similar
  WireGuard-based private network)

**Never expose this directly to the public internet** (no port-forwarding, no
public reverse proxy, no Tailscale Funnel) unless you add your own
authentication layer in front of it first.

## Credits

Built with [Claude Code](https://claude.com/claude-code).

The three-phase model comes from Barry Zimmerman's work on self-regulated
learning:

- Zimmerman, B. J. (1989). A social cognitive view of self-regulated academic
  learning. *Journal of Educational Psychology*, 81(3), 329–339.
- Zimmerman, B. J. (2000). Attaining self-regulation: A social cognitive
  perspective. In M. Boekaerts, P. R. Pintrich, & M. Zeidner (Eds.),
  *Handbook of Self-Regulation* (pp. 13–39). Academic Press.

## License

MIT — see [LICENSE](LICENSE).

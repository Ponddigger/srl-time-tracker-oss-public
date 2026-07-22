# Deployment guide

This app is a single Docker image with no external dependencies, so it will
run on pretty much any machine that can run Docker: a NAS, a home server, a
VPS, a Raspberry Pi, whatever you've got. This guide is written generically —
swap in your own host's IP/hostname and username wherever you see
`<HOST-IP>` and `<user>`.

One example is called out specifically because it's a common (and slightly
awkward) case: **QNAP NAS with Container Station**. If that's not your setup,
skip those notes — everything else applies to any Docker host.

## Prerequisites

- Docker and Docker Compose installed on the host (`docker compose version`
  should work; older installs may need `docker-compose` instead)
- Network access to the host on whatever port you choose (default `8765`)
- The three files this app needs: `app.py`, `index.html`, `Dockerfile`, plus
  `docker-compose.yml` and `.dockerignore`

## Option A — clone with git (if the host has git)

```bash
ssh <user>@<HOST-IP>
git clone <this-repo-url>
cd srl-time-tracker
mkdir -p data
docker compose up -d --build
```

## Option B — copy files with scp (if the host has no git)

Some NAS devices don't ship `git`. From your dev machine:

```bash
scp app.py index.html Dockerfile docker-compose.yml .dockerignore \
    <user>@<HOST-IP>:/path/to/srl-time-tracker/
ssh <user>@<HOST-IP>
cd /path/to/srl-time-tracker
mkdir -p data
docker compose up -d --build
```

To deploy a later code change, repeat the `scp` for the files that changed,
then rebuild:

```bash
scp app.py index.html <user>@<HOST-IP>:/path/to/srl-time-tracker/
ssh <user>@<HOST-IP> "cd /path/to/srl-time-tracker && docker compose up -d --build"
```

## Before you start it

Edit `docker-compose.yml` and set `TZ` to your own timezone (it ships as
`Europe/Stockholm` — see the inline comment). This matters because the app
computes ISO weeks in local time; the wrong timezone means weeks roll over at
the wrong moment.

## Verify it's running

```bash
docker compose ps                # should show "running"
docker compose logs --tail 20    # should print the startup banner
```

Then open `http://<HOST-IP>:8765` from a browser on the same network.

## Persisting data

The `./data` folder on the host is mounted into the container at
`/app/data` (see the `volumes:` line in `docker-compose.yml`). That's where
`srl.db` (SQLite) and `mastered-time-log.xlsx` live. Rebuilding or replacing
the container image never touches this folder — but you should still include
it in your host's regular backup job, since it's the single source of truth
for your data.

## QNAP Container Station notes

If you're specifically deploying to a QNAP NAS via Container Station, a few
things differ from a typical Linux box:

- **Docker needs `sudo` on QNAP.** Prefix the `docker compose` commands above
  with `sudo`.
- **QNAP often has no `git`** pre-installed and it's awkward to add, so
  Option B (scp) above is usually the practical path.
- If `docker compose` (with a space) isn't found, QNAP's older Container
  Station may only ship the standalone `docker-compose` (with a hyphen), or
  you may need the full binary path, e.g.
  `/share/CACHEDEV1_DATA/.qpkg/container-station/bin/docker compose`.
- Enable SSH first: Control Panel → Telnet / SSH → *Allow SSH connection*.

None of this is QNAP-specific in principle — any minimal NAS OS with an older
or nonstandard Docker install may need the same workarounds.

## Remote access without exposing it publicly

Because this app has **no authentication** (see the security warning in the
[README](README.md)), don't port-forward it to the public internet. If you
want to reach it from outside your home network, put it on a private overlay
network instead — [Tailscale](https://tailscale.com) is a straightforward,
free option: install it on the host and on your phone/laptop, then reach the
app at `http://<host's-tailscale-name>:8765` from anywhere, without opening
any port to the public internet.

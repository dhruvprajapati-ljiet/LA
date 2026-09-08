# Permanent fix: SQLite corruption on PythonAnywhere

## Why the site kept dying

Live `db.sqlite3` was repeatedly corrupted (header wiped to zeros → `file is not a database` → Unhandled Exception).

Main causes on PythonAnywhere:

1. **WAL journal mode** + multiple web workers writing the same SQLite file  
2. **No automatic verified backups**, so every failure needed a manual PC upload  

## What we changed (permanent SQLite hardening)

| Change | Effect |
|--------|--------|
| Default `SQLITE_JOURNAL_MODE=DELETE` (not WAL) | Stops the usual multi-worker WAL corruption |
| `PRAGMA synchronous=FULL` | Safer writes |
| `python manage.py ensure_sqlite_healthy` | Checks DB; **auto-restores** from `backups/` if corrupt |
| `python manage.py backup_sqlite` | Verified backups + `db_backup_latest.sqlite3` |
| Daily task script `scripts/pa_daily_sqlite_backup.sh` | Keeps last 14 good copies |
| Deploy script backs up **before** migrate | Safer updates |

## One-time recovery (site down now)

### A) Upload your good local DB (last time)

1. Bash:

```bash
cd ~/attendance_portal
source ~/.virtualenvs/myenv/bin/activate
cp -a db.sqlite3 db.sqlite3.BROKEN_$(date +%Y%m%d_%H%M%S) 2>/dev/null || true
rm -f db.sqlite3-wal db.sqlite3-shm
mkdir -p backups
```

2. **Files** tab → upload PC file  
   `Desktop/attendance_portal-main/db.sqlite3`  
   into `/home/LJIET/attendance_portal/db.sqlite3`

3. Then:

```bash
cd ~/attendance_portal
source ~/.virtualenvs/myenv/bin/activate
git pull origin main
python scripts/ensure_pythonanywhere_env.py
python manage.py ensure_sqlite_healthy --backup
# Replace WSGI with deploy/wsgi_pythonanywhere_ljiet.py if not already
touch /var/www/*_wsgi.py
```

4. **Web → Reload**

After this, you should **not** need manual uploads again — restore comes from `backups/`.

## Enable automatic daily backup (required)

PythonAnywhere → **Tasks** → Add a new scheduled task:

| Field | Value |
|-------|--------|
| Command | `/home/LJIET/attendance_portal/scripts/pa_daily_sqlite_backup.sh` |
| Hour | e.g. `2` (2 AM UTC) daily |

Or hourly for extra safety:

```text
/home/LJIET/attendance_portal/scripts/pa_daily_sqlite_backup.sh
```

Confirm backups exist:

```bash
ls -lah ~/attendance_portal/backups/
```

You should see `db_backup_latest.sqlite3` plus stamped files.

## If the DB corrupts again

With backups in place, just:

```bash
cd ~/attendance_portal
source ~/.virtualenvs/myenv/bin/activate
python manage.py ensure_sqlite_healthy
touch /var/www/*_wsgi.py
```

Or **Web → Reload** (workers also run the health check on start and auto-restore).

## Long-term best option: PostgreSQL

SQLite on a multi-worker web host will always be riskier than Postgres. When ready:

1. PythonAnywhere → **Databases** → create Postgres DB + user  
2. Put credentials in `.env` (see `deploy/pythonanywhere-ljiet.env.example` Option B)  
3. Remove / comment `SQLITE_PATH`  
4. Run:

```bash
python manage.py migrate_sqlite_to_postgresql --sqlite-path db.sqlite3 --flush
```

5. Reload web app  

Postgres does not suffer this SQLite file-corruption class of failures.

# Convert db.sqlite3 -> PostgreSQL using manage.py migrate_sqlite_to_postgresql
# Usage: .\scripts\convert_db_to_postgresql.ps1
# You need a running PostgreSQL database (local install, Neon, Supabase, etc.)

$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $Root

if (-not (Test-Path 'db.sqlite3')) {
    Write-Error 'db.sqlite3 not found in project root.'
}

Write-Host 'Install Python driver…'
python -m pip install -q "psycopg[binary]>=3.1.0"

$url = Read-Host 'Paste PostgreSQL DATABASE_URL (postgres://user:pass@host:5432/dbname)'
if (-not $url.Trim()) { Write-Error 'DATABASE_URL is required.' }

$envPath = Join-Path $Root '.env'
$lines = @()
if (Test-Path $envPath) {
    $lines = Get-Content $envPath | Where-Object {
        $_ -notmatch '^\s*(DATABASE_URL|DB_ENGINE|POSTGRES_)'
    }
}
$lines += "DATABASE_URL=$url"
$lines | Set-Content $envPath -Encoding utf8
Write-Host "Updated $envPath"

Write-Host 'Copying SQLite -> PostgreSQL (flush + import)…'
python manage.py migrate_sqlite_to_postgresql --sqlite-path db.sqlite3 --flush --noinput

Write-Host 'Done. Start server with: python manage.py runserver'

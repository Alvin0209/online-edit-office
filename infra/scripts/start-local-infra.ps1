$ErrorActionPreference = 'Stop'

$PgBin = if ($env:PG_BIN) { $env:PG_BIN } else { "E:\tools\postgres16\pgsql\bin" }
$DataDir = if ($env:OFFICE_DATA_DIR) { $env:OFFICE_DATA_DIR } else { "E:\data\online-office" }
$PgData = Join-Path $DataDir "pgdata"
$PgLog = Join-Path $DataDir "postgres.log"
$WeedExe = if ($env:WEED_EXE) { $env:WEED_EXE } else { "E:\tools\seaweedfs\weed.exe" }
$WeedData = Join-Path $DataDir "seaweedfs"
$WeedOutLog = Join-Path $DataDir "seaweedfs.out.log"
$WeedErrLog = Join-Path $DataDir "seaweedfs.err.log"
$S3Config = (Resolve-Path (Join-Path $PSScriptRoot "..\seaweedfs\s3.json")).Path

New-Item -ItemType Directory -Force -Path $PgData, $WeedData | Out-Null

# 1. Initialize PostgreSQL 16 data directory on E drive if needed
if (-not (Test-Path (Join-Path $PgData "PG_VERSION"))) {
    Write-Host "[infra] Initializing PostgreSQL 16 cluster at $PgData ..."
    $pwFile = Join-Path $env:TEMP "pg_init_pw.txt"
    Set-Content -Path $pwFile -Value "office_dev_pass" -NoNewline -Encoding ASCII
    try {
        & "$PgBin\initdb.exe" -D $PgData -U office --pwfile=$pwFile -E UTF8 --locale=C -A scram-sha-256
        if ($LASTEXITCODE -ne 0) { throw "initdb failed with code $LASTEXITCODE" }
    } finally {
        Remove-Item $pwFile -ErrorAction SilentlyContinue
    }
}

# 2. Start PostgreSQL 16 if not already running
& "$PgBin\pg_isready.exe" -h 127.0.0.1 -p 5432 -U office 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Host "[infra] Starting PostgreSQL 16 on 127.0.0.1:5432 ..."
    & "$PgBin\pg_ctl.exe" -D $PgData -l $PgLog -o "-h 127.0.0.1 -p 5432" start
    if ($LASTEXITCODE -ne 0) { throw "pg_ctl start failed" }
} else {
    Write-Host "[infra] PostgreSQL 16 already running on 127.0.0.1:5432"
}

# 3. Ensure database `online_office` exists
$env:PGPASSWORD = "office_dev_pass"
$dbExists = & "$PgBin\psql.exe" -h 127.0.0.1 -p 5432 -U office -d postgres -tAc "SELECT 1 FROM pg_database WHERE datname='online_office'"
if ("$dbExists".Trim() -ne "1") {
    Write-Host "[infra] Creating database online_office ..."
    & "$PgBin\createdb.exe" -h 127.0.0.1 -p 5432 -U office online_office
    if ($LASTEXITCODE -ne 0) { throw "createdb failed" }
}
Remove-Item Env:PGPASSWORD -ErrorAction SilentlyContinue

# 4. Start SeaweedFS S3 server on 127.0.0.1:8333 if not running
$s3Up = Test-NetConnection -ComputerName 127.0.0.1 -Port 8333 -InformationLevel Quiet -WarningAction SilentlyContinue
if (-not $s3Up) {
    Write-Host "[infra] Starting SeaweedFS S3 on 127.0.0.1:8333 (data: $WeedData) ..."
    Start-Process -FilePath $WeedExe `
        -ArgumentList "server", "-dir=$WeedData", "-s3", "-s3.port=8333", "-s3.config=$S3Config", "-volume.max=100" `
        -WindowStyle Hidden `
        -RedirectStandardOutput $WeedOutLog `
        -RedirectStandardError $WeedErrLog
    for ($i = 0; $i -lt 20; $i++) {
        Start-Sleep -Milliseconds 500
        if (Test-NetConnection -ComputerName 127.0.0.1 -Port 8333 -InformationLevel Quiet -WarningAction SilentlyContinue) {
            break
        }
    }
    Write-Host "[infra] SeaweedFS S3 started on http://127.0.0.1:8333"
} else {
    Write-Host "[infra] SeaweedFS S3 already listening on 127.0.0.1:8333"
}

Write-Host "[infra] Local E-drive pure-permissive infrastructure is READY."

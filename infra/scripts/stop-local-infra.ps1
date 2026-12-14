$PgBin = "E:\tools\postgres16\pgsql\bin"
$PgData = "E:\data\online-office\pgdata"

if (Test-Path "$PgBin\pg_ctl.exe") {
    & "$PgBin\pg_ctl.exe" -D $PgData stop -m fast 2>$null
}
Get-Process -Name "weed" -ErrorAction SilentlyContinue | Stop-Process -Force
Write-Host "[infra] Stopped PostgreSQL 16 and SeaweedFS."

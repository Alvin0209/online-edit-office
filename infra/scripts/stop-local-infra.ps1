$PgBin = if ($env:PG_BIN) { $env:PG_BIN } else { "E:\tools\postgres16\pgsql\bin" }
$DataDir = if ($env:OFFICE_DATA_DIR) { $env:OFFICE_DATA_DIR } else { "E:\data\online-office" }
$PgData = Join-Path $DataDir "pgdata"
$WeedExe = if ($env:WEED_EXE) { $env:WEED_EXE } else { "E:\tools\seaweedfs\weed.exe" }
$WeedProcessName = [System.IO.Path]::GetFileNameWithoutExtension($WeedExe)

if (Test-Path "$PgBin\pg_ctl.exe") {
    & "$PgBin\pg_ctl.exe" -D $PgData stop -m fast 2>$null
}
Get-Process -Name $WeedProcessName -ErrorAction SilentlyContinue | Stop-Process -Force
Write-Host "[infra] Stopped PostgreSQL 16 and SeaweedFS."

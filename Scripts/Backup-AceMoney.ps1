<#
.SYNOPSIS
  Back up the AceMoney book before it is changed.
.DESCRIPTION
  Copies AceMoney\Skysource.amj to AceMoney\Backups\Skysource_<yyyyMMdd_HHmmss>.amj
  and verifies the copy by SHA-256. Refuses to run while AceMoney is open, so the
  backup is never taken from a half-saved file. Old backups are never deleted.
#>
param(
  [string]$Source = (Join-Path $PSScriptRoot '..\AceMoney\Skysource.amj'),
  [string]$BackupDir = (Join-Path $PSScriptRoot '..\AceMoney\Backups')
)
$ErrorActionPreference = 'Stop'

if (Get-Process -Name 'AceMoney*' -ErrorAction SilentlyContinue) {
  throw 'AceMoney is running. Close it, then run the backup again.'
}
$Source = (Resolve-Path $Source).Path
$BackupDir = (New-Item -ItemType Directory -Force $BackupDir).FullName

$name = [IO.Path]::GetFileNameWithoutExtension($Source)
$target = Join-Path $BackupDir ("{0}_{1:yyyyMMdd_HHmmss}.amj" -f $name, (Get-Date))
Copy-Item -LiteralPath $Source -Destination $target

$srcHash = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
$dstHash = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
if ($srcHash -ne $dstHash) {
  Remove-Item -LiteralPath $target
  throw "Backup hash mismatch; backup removed. Source: $Source"
}
Write-Host "Backed up $Source"
Write-Host "       -> $target ($((Get-Item $target).Length) bytes, SHA256 $($dstHash.Substring(0,12))...)"

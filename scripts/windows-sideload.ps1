param(
  [Parameter(Mandatory = $true)][string]$ManifestPath,
  [ValidateSet("Developer", "TrustedCatalog")][string]$Method = "Developer",
  [switch]$ClearCache,
  [switch]$Uninstall
)
$ErrorActionPreference = "Stop"
$Id = "7c4a91e8-6d2f-4b93-a4f1-3e8d71c02b54"
$DevKey = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
$CatKey = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{$Id}"
$WefCache = Join-Path $env:LOCALAPPDATA "Microsoft\Office\16.0\Wef"
$CatDir = Join-Path $env:USERPROFILE ".powerpoint-live\catalog"

if ($ClearCache -and (Test-Path $WefCache)) {
  Get-ChildItem -Path $WefCache -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
  Write-Host "Cleared Office 16.0 WEF cache."
}

if ($Uninstall) {
  Remove-ItemProperty -Path $DevKey -Name $Id -ErrorAction SilentlyContinue
  Remove-Item -Path $CatKey -Recurse -Force -ErrorAction SilentlyContinue
  Remove-Item -Path $CatDir -Recurse -Force -ErrorAction SilentlyContinue
  Write-Host "Uninstalled PowerPoint Live sideload entries. Restart PowerPoint."
  exit 0
}

$Resolved = (Resolve-Path $ManifestPath).Path
if ($Method -eq "Developer") {
  New-Item -Path $DevKey -Force | Out-Null
  New-ItemProperty -Path $DevKey -Name $Id -Value $Resolved -PropertyType String -Force | Out-Null
  Write-Host "Registered via Office 16.0 WEF\Developer -> $Resolved"
  Write-Host "Restart PowerPoint (O365BusinessRetail 16.0.20625+ en-US) -> Home -> PowerPoint Live -> Open Sidebar."
} else {
  New-Item -ItemType Directory -Path $CatDir -Force | Out-Null
  Copy-Item -Path $Resolved -Destination (Join-Path $CatDir "manifest.xml") -Force
  $Share = "PowerPointLiveCatalog"
  if (-not (Get-SmbShare -Name $Share -ErrorAction SilentlyContinue)) {
    try { New-SmbShare -Name $Share -Path $CatDir -ReadAccess "$env:USERDOMAIN\$env:USERNAME" | Out-Null }
    catch { Write-Warning "Create SMB share '$Share' for $CatDir as admin, or rerun with -Method Developer." }
  }
  New-Item -Path $CatKey -Force | Out-Null
  New-ItemProperty -Path $CatKey -Name "Id" -Value "{$Id}" -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $CatKey -Name "Url" -Value "\\localhost\$Share" -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $CatKey -Name "Flags" -Value 1 -PropertyType DWord -Force | Out-Null
  Write-Host "Registered TrustedCatalog \\localhost\$Share. Restart PowerPoint -> Home -> Add-ins -> Shared Folder."
}

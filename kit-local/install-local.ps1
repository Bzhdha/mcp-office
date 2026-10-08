<#
.SYNOPSIS
  Installe (ou met à jour) le serveur MCP Office sur ce poste Windows : WSL + Docker, démarrage automatique, raccourci.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\kit-local\install-local.ps1
  powershell -ExecutionPolicy Bypass -File .\kit-local\install-local.ps1 -Distro Ubuntu-24.04 -CleVers C:\temp\cle.txt

.PARAMETER Distro
  Distribution WSL qui héberge Docker (défaut : Ubuntu).
.PARAMETER CleVers
  Écrit la clé d'API du serveur dans ce fichier (utilisé par l'installation d'avv_forge).
.PARAMETER SansDemarrageAuto
  N'installe ni la tâche planifiée ni le raccourci « MCP Office - démarrer le serveur » du Bureau.
#>
param(
  [string]$Distro = "Ubuntu",
  [string]$CleVers = "",
  [switch]$SansDemarrageAuto
)
$ErrorActionPreference = "Stop"
$Kit = $PSScriptRoot
$Src = Split-Path $Kit -Parent
function Ok($m) { Write-Host "  [OK] $m" -ForegroundColor Green }
function Warn($m) { Write-Host "  [!]  $m" -ForegroundColor Yellow }
function Step($m) { Write-Host "`n== $m" -ForegroundColor Cyan }
function Sante { try { (Invoke-WebRequest -UseBasicParsing -TimeoutSec 3 "http://127.0.0.1:8000/health").Content -eq '{"ok":true}' } catch { $false } }

Step "1/4 WSL"
if (-not (Get-Command wsl.exe -ErrorAction SilentlyContinue)) { throw "WSL absent. Dans un PowerShell administrateur : wsl --install -d Ubuntu, redémarrer, puis relancer ce script." }
$test = (& wsl.exe -d $Distro -- echo ok 2>$null) -join ""
if ($test -notmatch "ok") { throw "Distribution WSL « $Distro » introuvable. Installer : wsl --install -d $Distro (ou -Distro <nom> ; liste : wsl -l -v)." }
Ok "distribution $Distro"
if (-not (Test-Path (Join-Path $Src "catalog\bundle"))) { Warn "catalog\bundle absent : le serveur démarrera sans les modèles d'entreprise embarqués" }

Step "2/4 Installation dans WSL (Docker)"
$srcWsl = (& wsl.exe -d $Distro -- wslpath -a ($Src -replace '\\', '/')) -join ""
$cleTmp = Join-Path $env:TEMP "mcp-office-cle.txt"
$cleWsl = (& wsl.exe -d $Distro -- wslpath -a ($cleTmp -replace '\\', '/')) -join ""
# le script est lu sans retours chariot (archive décompressée sous Windows)
& wsl.exe -d $Distro -- bash -c "tr -d '\r' < '$srcWsl/kit-local/install-local.sh' | bash -s -- '$srcWsl' '$cleWsl'"
if ($LASTEXITCODE -ne 0) { throw "Installation dans WSL en échec (code $LASTEXITCODE) : voir les messages ci-dessus." }
Ok "conteneur mcp-office démarré"

Step "3/4 Démarrage automatique"
if ($SansDemarrageAuto) {
  Warn "ignoré (-SansDemarrageAuto) : lancer le serveur avec « wsl -d $Distro » puis docker compose up -d"
} else {
  $dest = Join-Path $env:LOCALAPPDATA "mcp-office"
  New-Item -ItemType Directory -Force -Path $dest | Out-Null
  (Get-Content (Join-Path $Kit "maintien-wsl.vbs") -Raw).Replace("__DISTRO__", $Distro) | Set-Content (Join-Path $dest "maintien-wsl.vbs") -Encoding ascii
  (Get-Content (Join-Path $Kit "demarrer-mcp-office.ps1") -Raw -Encoding UTF8).Replace("__DISTRO__", $Distro) | Set-Content (Join-Path $dest "demarrer-mcp-office.ps1") -Encoding utf8
  $vbs = Join-Path $dest "maintien-wsl.vbs"
  try {
    $act = New-ScheduledTaskAction -Execute "wscript.exe" -Argument "`"$vbs`""
    $trg = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
    $set = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    Register-ScheduledTask -TaskName "MCP Office - maintien WSL" -Action $act -Trigger $trg -Settings $set -Force | Out-Null
    Ok "tâche planifiée « MCP Office - maintien WSL » (à l'ouverture de session)"
  } catch {
    $startup = [Environment]::GetFolderPath("Startup")
    $ws = New-Object -ComObject WScript.Shell
    $l = $ws.CreateShortcut((Join-Path $startup "MCP Office - maintien WSL.lnk")); $l.TargetPath = "wscript.exe"; $l.Arguments = "`"$vbs`""; $l.Save()
    Ok "démarrage automatique via le dossier Démarrage (tâche planifiée refusée : $($_.Exception.Message))"
  }
  $menu = Join-Path ([Environment]::GetFolderPath("Desktop")) "MCP Office - démarrer le serveur.lnk"
  $ws = New-Object -ComObject WScript.Shell
  $l = $ws.CreateShortcut($menu)
  $l.TargetPath = "powershell.exe"
  $l.Arguments = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$(Join-Path $dest 'demarrer-mcp-office.ps1')`""
  $l.IconLocation = "imageres.dll,109"; $l.Description = "Démarre le serveur MCP Office local"; $l.Save()
  Ok "raccourci « MCP Office - démarrer le serveur » (Bureau)"
  Start-Process wscript.exe -ArgumentList "`"$vbs`"" -WindowStyle Hidden
}

Step "4/4 Contrôle"
for ($i = 0; $i -lt 20 -and -not (Sante); $i++) { Start-Sleep 3 }
if (Sante) { Ok "http://127.0.0.1:8000/health répond" } else { Warn "le serveur ne répond pas encore sur http://127.0.0.1:8000 (voir docker compose logs dans WSL)" }
if (Test-Path $cleTmp) {
  $cle = (Get-Content $cleTmp -Raw).Trim(); Remove-Item $cleTmp -Force
  if ($CleVers) { Set-Content -Path $CleVers -Value $cle -Encoding ascii -NoNewline; Ok "clé d'API écrite dans $CleVers" }
  else { Ok "clé d'API : $($cle.Substring(0,6))… (complète : wsl -d $Distro -- bash -lc 'grep MCP_API_KEY ~/mcp-office-local/mcp-office/.env')" }
}
Write-Host "`nMCP Office installé : http://127.0.0.1:8000/mcp" -ForegroundColor Green

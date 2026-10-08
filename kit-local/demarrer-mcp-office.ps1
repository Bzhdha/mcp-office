# Démarre le serveur MCP Office local (WSL + Docker) et vérifie qu'il répond sur http://127.0.0.1:8000/mcp
param([switch]$Silencieux)
$Distro = "__DISTRO__"
$url = "http://127.0.0.1:8000/health"
function Ok { try { (Invoke-WebRequest -UseBasicParsing -TimeoutSec 3 $url).Content -eq '{"ok":true}' } catch { $false } }
function Message($texte, $icone) {
  if ($Silencieux) { Write-Output $texte; return }
  Add-Type -AssemblyName System.Windows.Forms
  [System.Windows.Forms.MessageBox]::Show($texte, "MCP Office", "OK", $icone) | Out-Null
}
if (-not (Ok)) {
  # 1. WSL actif en arrière-plan (comme la tâche planifiée)
  $actif = Get-CimInstance Win32_Process -Filter "Name='wsl.exe'" | Where-Object { $_.CommandLine -match 'sleep infinity' }
  if (-not $actif) { Start-Process wscript.exe -ArgumentList "`"$env:LOCALAPPDATA\mcp-office\maintien-wsl.vbs`"" -WindowStyle Hidden }
  for ($i = 0; $i -lt 30 -and -not (Ok); $i++) { Start-Sleep 3 }
  # 2. Conteneur arrêté (ex. docker compose down) : le relancer
  if (-not (Ok)) {
    wsl.exe -d $Distro -- bash -lc "export PATH=`$PATH:/snap/bin; cd `${MCP_OFFICE_HOME:-`$HOME/mcp-office-local}/mcp-office && docker compose up -d" | Out-Null
    for ($i = 0; $i -lt 30 -and -not (Ok); $i++) { Start-Sleep 3 }
  }
}
if (Ok) { Message "Le serveur MCP Office est démarré.`n`nAdresse : http://127.0.0.1:8000/mcp" "Information" ; exit 0 }
Message "Le serveur MCP Office ne répond pas.`n`nVérifiez Docker dans WSL ($Distro) :`ncd ~/mcp-office-local/mcp-office && docker compose logs" "Warning"; exit 1

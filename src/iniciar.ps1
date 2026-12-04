# FinanceFlow - abre la pantalla local y arranca el servidor si no esta en marcha.
# El servidor lee Outlook al arrancar y despues cada N minutos (configurable en la pantalla).
# ASCII a proposito (PowerShell 5.1 lee .ps1 sin BOM como ANSI).
param([int]$Puerto = 8765)
$raiz = Split-Path $PSScriptRoot
$url = "http://localhost:$Puerto/"

function Vivo {
  # 127.0.0.1 y no "localhost": en Windows "localhost" prueba antes ::1 y tarda ~2 s en fallar
  try { (Invoke-WebRequest "http://127.0.0.1:$Puerto/api/estado" -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200 } catch { $false }
}

$msg = 'FinanceFlow ya estaba en marcha'
if (-not (Vivo)) {
  $py = Get-Command python -ErrorAction SilentlyContinue
  if (-not $py) { $py = Get-Command py -ErrorAction SilentlyContinue }
  if (-not $py) { Write-Output 'ERROR: Python 3 no esta instalado (https://www.python.org/downloads/)'; exit 1 }
  Start-Process $py.Source -ArgumentList "`"$raiz\src\servidor.py`" --puerto $Puerto" -WindowStyle Hidden -WorkingDirectory $raiz
  for ($i = 0; $i -lt 20 -and -not (Vivo); $i++) { Start-Sleep -Milliseconds 500 }
  if (-not (Vivo)) { Write-Output 'ERROR: el servidor no arranco'; exit 1 }
  $msg = 'FinanceFlow arrancado (leyendo Outlook)'
}
Start-Process $url
Write-Output "$msg -> $url"

# FinanceFlow - EJECUTA los movimientos propuestos por las reglas 'mover' (Outlook clasico, COM).
# Es la UNICA escritura del proyecto y solo la lanza servidor.py si el usuario activo el "modo escritura".
# Solo hace Move() de un correo a otra carpeta de correo. Nunca borra, envia ni modifica contenido.
# Lee data\plan_mover.json; escribe data\ultimo_movimiento.json y anade lineas a data\auditoria.log.
# Nota: ASCII a proposito (PowerShell 5.1 lee .ps1 sin BOM como ANSI).
param([string]$Plan, [string]$Salida, [string]$Auditoria)
$ErrorActionPreference = 'Stop'
$data = Join-Path $PSScriptRoot '..\data'
if (-not $Plan) { $Plan = Join-Path $data 'plan_mover.json' }
if (-not $Salida) { $Salida = Join-Path $data 'ultimo_movimiento.json' }
if (-not $Auditoria) { $Auditoria = Join-Path $data 'auditoria.log' }

$plan = Get-Content $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
$utf8 = New-Object Text.UTF8Encoding $false
$movidos = New-Object System.Collections.Generic.List[object]
$omitidos = 0; $errores = 0

function Auditar($res, $p, $detalle) {
  $l = [ordered]@{ t = (Get-Date).ToString('s'); accion = 'mover'; resultado = $res; asunto = [string]$p.asunto; origen = [string]$p.origen; destino = [string]$p.destino; detalle = $detalle }
  [IO.File]::AppendAllText($Auditoria, (($l | ConvertTo-Json -Compress) + "`r`n"), $utf8)
}

foreach ($p in @($plan.movimientos)) {
  try {
    $m = $ns.GetItemFromID([string]$p.id)
    $dest = $ns.GetFolderFromID([string]$p.destino_id, [string]$p.destino_store)
    if ($m.Class -ne 43) { $omitidos++; Auditar 'omitido' $p 'no es un correo'; continue }
    if ($m.Parent.EntryID -eq $dest.EntryID) { $omitidos++; Auditar 'omitido' $p 'ya estaba en la carpeta destino'; continue }
    $null = $m.Move($dest)
    $movidos.Add([string]$p.id)
    Auditar 'movido' $p ''
  } catch {
    $errores++
    Auditar 'error' $p ([string]$_.Exception.Message)
  }
}

$doc = [ordered]@{ fecha = (Get-Date).ToString('s'); movidos = $movidos.ToArray(); omitidos = $omitidos; errores = $errores }
New-Item -ItemType Directory -Force -Path (Split-Path $Salida) | Out-Null
[IO.File]::WriteAllText($Salida, ($doc | ConvertTo-Json -Depth 4), $utf8)
Write-Output ("OK: {0} movidos, {1} omitidos, {2} errores" -f $movidos.Count, $omitidos, $errores)

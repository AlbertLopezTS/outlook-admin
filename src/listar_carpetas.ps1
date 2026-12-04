# FinanceFlow - lista las carpetas de correo de TODOS los buzones del perfil de Outlook (SOLO LECTURA).
# Uso: powershell.exe -NoProfile -STA -File src\listar_carpetas.ps1 [-Salida ruta.json]
# Solo lee nombre, ruta y numero de correos. No lee asuntos, remitentes ni cuerpos.
# Nota: ASCII a proposito (PowerShell 5.1 lee .ps1 sin BOM como ANSI).
param([string]$Salida)
$ErrorActionPreference = 'Stop'
if (-not $Salida) { $Salida = Join-Path $PSScriptRoot '..\data\carpetas.json' }

$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
# Carpetas especiales por su codigo de Outlook (no por nombre, que depende del idioma)
$especiales = @{ 3 = 'eliminados'; 4 = 'salida'; 5 = 'enviados'; 6 = 'bandeja'; 16 = 'borradores'; 23 = 'spam' }
$rxSistema = '(?i)^(Sync Issues|Conflicts|Local Failures|Server Failures|Conversation History|Historial de conversaciones|Problemas de sincroniza|Conflictos|Errores del)'
$tiposStore = @{ 0 = 'principal'; 1 = 'delegado'; 2 = 'publico'; 3 = 'otro' }

function Walk($f, $prof, $esp, $lista, $storeId) {
  if ($f.DefaultItemType -eq 0) {
    $n = $null
    try { $n = $f.Items.Count } catch {}
    $tipo = 'normal'
    if ($esp.ContainsKey($f.EntryID)) { $tipo = $esp[$f.EntryID] }
    elseif ($f.Name -match $rxSistema) { $tipo = 'sistema' }
    $lista.Add([pscustomobject][ordered]@{
      nombre = $f.Name
      ruta = ($f.FolderPath -replace '^\\\\[^\\]+\\', '')
      entry_id = $f.EntryID
      store_id = $storeId
      profundidad = $prof
      correos = $n
      tipo = $tipo
    })
  }
  foreach ($c in $f.Folders) { Walk $c ($prof + 1) $esp $lista $storeId }
}

$buzones = New-Object System.Collections.Generic.List[object]
foreach ($s in $ns.Stores) {
  $esp = @{}
  foreach ($k in $especiales.Keys) { try { $esp[$s.GetDefaultFolder($k).EntryID] = $especiales[$k] } catch {} }
  $lista = New-Object System.Collections.Generic.List[object]
  $err = $null
  try { foreach ($c in $s.GetRootFolder().Folders) { Walk $c 0 $esp $lista $s.StoreID } }
  catch { $err = [string]$_.Exception.Message }
  $tt = 'otro'
  try { $tt = $tiposStore[[int]$s.ExchangeStoreType] } catch {}
  $cache = $false
  try { $cache = [bool]$s.IsCachedExchange } catch {}   # falla en algunos buzones delegados
  $buzones.Add([pscustomobject][ordered]@{
    nombre = $s.DisplayName
    store_id = $s.StoreID
    tipo = $tt
    cacheado = $cache
    error = $err
    carpetas = $lista.ToArray()   # OJO: @($lista) falla en PS 5.1 con listas genericas vacias
  })
}

$doc = [ordered]@{ generado = (Get-Date).ToString('s'); buzones = $buzones.ToArray() }
New-Item -ItemType Directory -Force -Path (Split-Path $Salida) | Out-Null
[IO.File]::WriteAllText($Salida, ($doc | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding $false))
$total = ($buzones | ForEach-Object { $_.carpetas.Count } | Measure-Object -Sum).Sum
Write-Output ("OK: {0} buzones, {1} carpetas de correo" -f $buzones.Count, $total)

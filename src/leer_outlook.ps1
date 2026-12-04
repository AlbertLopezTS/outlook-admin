# FinanceFlow - extractor de SOLO LECTURA (Outlook clasico, COM).
# Uso: powershell.exe -NoProfile -STA -File src\leer_outlook.ps1 [-Dias 90] [-Salida ruta.json] [-Config ruta.json]
# Lee data\config.json (carpetas elegidas, reglas y filtros). Sin configuracion: solo la bandeja de entrada.
# No modifica, mueve ni envia nada. Guarda en data\ (local, fuera de git) el texto de los mensajes de los hilos mostrados, para leerlos en pantalla.
# La accion de regla 'mover' solo genera una PROPUESTA (campo mover_a); nunca mueve nada.
# Nota: ASCII a proposito (PowerShell 5.1 lee .ps1 sin BOM como ANSI); '.' = vocal acentuada.
param([int]$Dias = 0, [string]$Salida, [string]$Config)
$ErrorActionPreference = 'Stop'
if (-not $Salida) { $Salida = Join-Path $PSScriptRoot '..\data\tareas.json' }
if (-not $Config) { $Config = Join-Path $PSScriptRoot '..\data\config.json' }

# ---------- Configuracion ----------
$cfg = $null
if (Test-Path $Config) { $cfg = Get-Content $Config -Raw -Encoding UTF8 | ConvertFrom-Json }
function Cfg($nombre, $def) { if ($cfg -and $null -ne $cfg.$nombre) { return $cfg.$nombre } else { return $def } }
if ($Dias -le 0) { $Dias = [int](Cfg 'dias' 90) }
$umbralAntiguo = [int](Cfg 'umbral_antiguo' 14)
$fl = Cfg 'filtros' $null
function Filtro($n) { if ($fl -and $null -ne $fl.$n) { return [bool]$fl.$n } else { return $true } }
$RuidoAsunto = 'cena de navidad|loter.a|black friday|descuentos?|webinar|newsletter|(encuesta|cuestionario|question.rio) de clima'
if ($fl -and $null -ne $fl.ruido_asunto) { $RuidoAsunto = [string]$fl.ruido_asunto }
$reglas = @()
if ($cfg -and $cfg.reglas) { $reglas = @(@($cfg.reglas) | Where-Object { $_.activa -ne $false }) }

# ---------- Expresiones ----------
$meses = @{ enero=1; febrero=2; marzo=3; abril=4; mayo=5; junio=6; julio=7; agosto=8; septiembre=9; setiembre=9; octubre=10; noviembre=11; diciembre=12;
            january=1; february=2; march=3; april=4; may=5; june=6; july=7; august=8; september=9; october=10; november=11; december=12 }
$mesRx = ($meses.Keys -join '|')
$trigger = '(antes\s+del?|para\s+el|hasta\s+el|vence(?:\s+el)?|vencimiento|fecha\s+l.mite|plazo|deadline|due(?:\s+date)?|by|no\s+later\s+than|a\s+m.s\s+tardar)'
$gap = '[^\d\r\n]{0,25}'
$rxTexto = '(?i)' + $trigger + $gap + '(\d{1,2})\s+(?:de\s+)?(' + $mesRx + ')(?:\s+(?:de\s+)?(\d{4}))?'
$rxNum   = '(?i)' + $trigger + $gap + '(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2,4}))?'
$rxRel   = '(?i)\b(?:para|antes\s+de|hasta|for|by)\s+(hoy|today|ma.ana|tomorrow)\b|\b(EOD)\b'
$rxUrg   = '(?i)\b(urgente|urgent|asap|cuanto\s+antes|inmediat\w*|prioridad|cr.tico|critical|recordatorio|reminder|pendiente|reiter\w*)\b'
$rxAuto  = '(?i)^\s*(automatic reply|respuesta autom.tica|accepted|aceptad[oa]|declined|rechazad[oa]|tentative|provisional|out of office|fuera de la oficina|undeliverable|no se puede entregar)\b'
$rxTeams = '(?i)(envi\w*\s+(un|\d+)\s+mensajes?|sent\s+(you\s+)?(a\s+)?message|actividad\s+perdida|missed\s+activity)'
$rxHdr   = '(?im)^(List-Unsubscribe|Precedence:\s*(bulk|list|junk)|Auto-Submitted:\s*auto-)'
$niveles = @('baja', 'media', 'alta', 'critica')
$rango = @{ baja = 0; media = 1; alta = 2; critica = 3 }

function Nivel($s) { if ($s -ge 6) { 'critica' } elseif ($s -ge 4) { 'alta' } elseif ($s -ge 2) { 'media' } else { 'baja' } }
function NivelFinal($s, $forz) { $a = Nivel $s; $i = [array]::IndexOf($niveles, $a); if ($forz -gt $i) { return $niveles[$forz] } else { return $a } }
function Recalc($r) { if ($r.respondido -or $r.forz -lt 0) { $r.urgencia = Nivel $r.puntuacion } else { $r.urgencia = NivelFinal $r.puntuacion $r.forz } }

function ToDate($d, $mo, $y, $ref) {
  try {
    $yy = if ($y) { [int]$y } else { $ref.Year }
    if ($yy -lt 100) { $yy += 2000 }
    $dt = Get-Date -Year $yy -Month $mo -Day $d -Hour 0 -Minute 0 -Second 0 -Millisecond 0
    if (-not $y -and $dt -lt $ref.Date.AddDays(-30)) { $dt = $dt.AddYears(1) }
    return $dt.Date
  } catch { return $null }
}

# Devuelve la primera fecha limite encontrada en el texto (o $null) y la frase que la origino.
function FechaDeTexto($texto, $ref) {
  $c = @()
  foreach ($m in [regex]::Matches($texto, $rxTexto)) {
    $mes = $meses[$m.Groups[3].Value.ToLower()]
    $dt = ToDate $m.Groups[2].Value $mes $m.Groups[4].Value $ref
    if ($dt) { $c += [pscustomobject]@{ Idx = $m.Index; Fecha = $dt; Frase = $m.Value; Rel = $false } }
  }
  foreach ($m in [regex]::Matches($texto, $rxNum)) {
    $mo = [int]$m.Groups[3].Value
    if ($mo -lt 1 -or $mo -gt 12) { continue }
    $dt = ToDate $m.Groups[2].Value $mo $m.Groups[4].Value $ref
    if ($dt) { $c += [pscustomobject]@{ Idx = $m.Index; Fecha = $dt; Frase = $m.Value; Rel = $false } }
  }
  foreach ($m in [regex]::Matches($texto, $rxRel)) {
    $w = ($m.Groups[1].Value + $m.Groups[2].Value).ToLower()
    $dt = if ($w -like 'ma*ana' -or $w -eq 'tomorrow') { $ref.Date.AddDays(1) } else { $ref.Date }
    $c += [pscustomobject]@{ Idx = $m.Index; Fecha = $dt; Frase = $m.Value; Rel = $true }
  }
  if ($c.Count -eq 0) { return $null }
  return ($c | Sort-Object Idx | Select-Object -First 1)
}

# ---------- Motor de reglas ----------
$smtpCache = @{}
function Smtp($m) {
  $a = [string]$m.SenderEmailAddress
  if ($m.SenderEmailType -eq 'SMTP') { return $a }
  if ($smtpCache.ContainsKey($a)) { return $smtpCache[$a] }
  $r = ''
  try { $r = [string]$m.Sender.GetExchangeUser().PrimarySmtpAddress } catch {}
  $smtpCache[$a] = $r
  return $r
}
function ValorCampo($campo, $ctx) {
  switch ($campo) {
    'asunto' { return $ctx.asunto }
    'remitente' { return ($ctx.remitente + ' ' + $ctx.email) }
    'destinatarios' { return $ctx.para }
    'cuerpo' { return $ctx.cuerpo }
    'carpeta' { return $ctx.carpeta }
    'importancia' { return $ctx.importancia }
    'adjuntos' { return $ctx.adjuntos }
    'leido' { return $ctx.leido }
    default { return '' }
  }
}
# 'valor' admite varias opciones separadas por ';' (basta con que coincida una).
function Cumple($c, $ctx) {
  $v = [string](ValorCampo $c.campo $ctx)
  $vals = @(([string]$c.valor) -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
  if ($c.op -eq 'regex') { try { return [regex]::IsMatch($v, [string]$c.valor, 'IgnoreCase') } catch { return $false } }
  if ($vals.Count -eq 0) { return $false }
  $ic = [StringComparison]::OrdinalIgnoreCase
  $hit = $false
  foreach ($x in $vals) {
    switch ($c.op) {
      'contiene'    { if ($v.IndexOf($x, $ic) -ge 0) { $hit = $true } }
      'no_contiene' { if ($v.IndexOf($x, $ic) -ge 0) { $hit = $true } }
      'igual'       { if ($v.Equals($x, $ic)) { $hit = $true } }
      'empieza'     { if ($v.StartsWith($x, $ic)) { $hit = $true } }
      'termina'     { if ($v.EndsWith($x, $ic)) { $hit = $true } }
    }
  }
  if ($c.op -eq 'no_contiene') { return (-not $hit) }
  return $hit
}

# ---------- Carpetas a analizar ----------
$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
$avisos = New-Object System.Collections.Generic.List[string]
$fuentes = New-Object System.Collections.Generic.List[object]
if ($cfg -and $cfg.carpetas -and @($cfg.carpetas).Count -gt 0) {
  foreach ($c in @($cfg.carpetas)) {
    try { $fuentes.Add($ns.GetFolderFromID($c.entry_id, $c.store_id)) }
    catch { $avisos.Add('carpeta no encontrada: ' + $c.ruta) }
  }
}
if ($fuentes.Count -eq 0) { $fuentes.Add($ns.GetDefaultFolder(6)) }   # olFolderInbox

$hoy = (Get-Date).Date
$desde = $hoy.AddDays(-$Dias).ToString('g')
$ventana = $Dias   # OJO: PowerShell no distingue mayusculas; $dias (dias hasta vencer) pisaba al parametro $Dias

# --- Indice de enviados (carpeta por defecto, NO por nombre) para saber que hilos ya se respondieron ---
$enviados = @{}
$envObjs = @{}   # referencias a tus enviados por hilo: el cuerpo solo se lee de los hilos que acaban en pantalla
$sentItems = $ns.GetDefaultFolder(5).Items   # olFolderSentMail
$sentItems.Sort('[SentOn]', $true)
$desdeEnv = $hoy.AddDays(-($Dias + 30)).ToString('g')
foreach ($s in $sentItems.Restrict("[SentOn] >= '$desdeEnv'")) {
  if ($s.Class -ne 43) { continue }
  $k = [string]$s.ConversationID
  $t = $s.SentOn.ToString('s')
  if (-not $enviados[$k] -or $t -gt $enviados[$k]) { $enviados[$k] = $t }
  if (-not $envObjs.ContainsKey($k)) { $envObjs[$k] = New-Object System.Collections.Generic.List[object] }
  $envObjs[$k].Add($s)
}
function CuerpoLimpio($b) {
  $b = [string]$b
  if ($b.Length -gt 6000) { $b = $b.Substring(0, 6000) }
  $c = [regex]::Match($b, '(?im)^\s*(De|From|Enviado\s+el|Sent|-{3,}\s*(Original|Mensaje))\b.*$')
  if ($c.Success -and $c.Index -gt 0) { $b = $b.Substring(0, $c.Index) }
  return $b.Trim()
}

# ---------- Lectura ----------
$descartados = @{}
$conteoReglas = @{}
$leidos = 0
$res = New-Object System.Collections.Generic.List[object]
foreach ($folder in $fuentes) {
  $ruta = ([string]$folder.FolderPath -replace '^\\\\[^\\]+\\', '')
  $items = $folder.Items
  $items.Sort('[ReceivedTime]', $true)
  $items = $items.Restrict("[ReceivedTime] >= '$desde'")
  foreach ($m in $items) {
    if ($m.Class -ne 43) { continue }          # solo MailItem
    $leidos++
    $rec = $m.ReceivedTime
    $asunto = [string]$m.Subject

    # --- Filtro de ruido (antes de leer el cuerpo) ---
    $ruido = $null
    if     ((Filtro 'respuestas_automaticas') -and $asunto -match $rxAuto) { $ruido = 'respuesta_automatica' }
    elseif ((Filtro 'notificaciones_teams') -and ($asunto -match $rxTeams -or [string]$m.SenderName -eq 'Microsoft Teams')) { $ruido = 'notificacion_teams' }
    elseif ($RuidoAsunto -and $asunto -match $RuidoAsunto) { $ruido = 'boletin_o_evento' }
    elseif (Filtro 'listas_distribucion') {
      try {
        $h = [string]$m.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x007D001E')
        if ($h -match $rxHdr) { $ruido = 'lista_distribucion' }
      } catch {}
    }
    if ($ruido) { $descartados[$ruido] = 1 + [int]$descartados[$ruido]; continue }

    $body = [string]$m.Body
    if ($body.Length -gt 6000) { $body = $body.Substring(0, 6000) }
    $cut = [regex]::Match($body, '(?im)^\s*(De|From|Enviado\s+el|Sent|-{3,}\s*(Original|Mensaje))\b.*$')
    if ($cut.Success -and $cut.Index -gt 0) { $body = $body.Substring(0, $cut.Index ) }  # ignora el hilo citado

    $marcado = ($m.FlagStatus -eq 2)
    $due = $null; $fuente = $null; $frase = $null; $f = $null
    if ($marcado -and $m.TaskDueDate.Year -lt 3000) { $due = $m.TaskDueDate.Date; $fuente = 'marca' }
    else {
      $f = FechaDeTexto ($asunto + "`n" + $body) $rec
      if ($f) { $due = $f.Fecha; $fuente = 'texto'; $frase = ($f.Frase -replace '\s+', ' ') }
    }

    # --- Reglas configurables (en orden; la primera que fija el tema manda) ---
    $forz = -1; $tema = $null; $ignorar = $false; $moverA = $null; $vencDias = $null; $extra = 0
    $aplicadas = New-Object System.Collections.Generic.List[string]
    if ($reglas.Count -gt 0) {
      $imp = @('baja', 'normal', 'alta')[[int]$m.Importance]
      $ctx = @{
        asunto = $asunto; remitente = [string]$m.SenderName; email = (Smtp $m); para = [string]$m.To
        cuerpo = $body; carpeta = [string]$folder.Name; importancia = $imp
        adjuntos = $(if ($m.Attachments.Count -gt 0) { 'si' } else { 'no' })
        leido = $(if ($m.UnRead) { 'no' } else { 'si' })
      }
      foreach ($r in $reglas) {
        $conds = @($r.condiciones)
        if ($conds.Count -eq 0) { continue }
        $cualquiera = ($r.operador -eq 'cualquiera')
        $ok = -not $cualquiera
        foreach ($c in $conds) {
          $cumple = Cumple $c $ctx
          if ($cualquiera) { if ($cumple) { $ok = $true; break } }
          else { if (-not $cumple) { $ok = $false; break } }
        }
        if (-not $ok) { continue }
        $aplicadas.Add([string]$r.nombre)
        $idr = if ($r.id) { [string]$r.id } else { [string]$r.nombre }
        $conteoReglas[$idr] = 1 + [int]$conteoReglas[$idr]
        $parar = $false
        foreach ($a in @($r.acciones)) {
          switch ($a.tipo) {
            'urgencia'         { $k = $rango[[string]$a.valor]; if ($null -ne $k -and $k -gt $forz) { $forz = $k } }
            'puntos'           { $extra += [int]$a.valor }
            'tema'             { if (-not $tema) { $tema = [string]$a.valor } }
            'ignorar'          { $ignorar = $true }
            'vencimiento_dias' { $vencDias = [int]$a.valor }
            'mover'            { if (-not $moverA) { $moverA = [string]$a.valor } }   # solo propuesta
            'detener'          { $parar = $true }
          }
        }
        if ($parar) { break }
      }
    }
    if ($ignorar) { $descartados['regla_ignorar'] = 1 + [int]$descartados['regla_ignorar']; continue }
    if ($null -ne $vencDias -and -not $due) { $due = $rec.Date.AddDays($vencDias); $fuente = 'regla'; $frase = 'regla: +' + $vencDias + ' d desde la recepcion' }

    # --- Puntuacion ---
    $score = $extra; $motivos = New-Object System.Collections.Generic.List[string]
    if ($aplicadas.Count -gt 0) { $motivos.Add('regla: ' + ($aplicadas -join ', ')) }
    if ($m.Importance -eq 2) { $score += 2; $motivos.Add('importancia alta') }
    if ($marcado) { $score += 1; $motivos.Add('marcado con bandera') }
    $ua = [regex]::Match($asunto, $rxUrg)
    if ($ua.Success) { $score += 2; $motivos.Add('asunto: ' + $ua.Value.ToLower()) }
    else {
      $ub = [regex]::Match($body, $rxUrg)
      if ($ub.Success) { $score += 1; $motivos.Add('texto: ' + $ub.Value.ToLower()) }
    }
    $dias = $null; $estado = 'sin_fecha'
    if ($due) {
      $dias = ($due - $hoy).Days
      if     ($dias -lt -$umbralAntiguo) { $estado = 'vencido_antiguo'; $motivos.Add("vencido hace $(-$dias) d (historico)") }
      elseif ($dias -lt 0)  { $estado = 'vencido';  $score += 4; $motivos.Add("vencido hace $(-$dias) d") }
      elseif ($dias -eq 0)  { $estado = 'hoy';      $score += 4; $motivos.Add('vence hoy') }
      elseif ($dias -le 2)  { $estado = 'proximo';  $score += 3; $motivos.Add("vence en $dias d") }
      elseif ($dias -le 7)  { $estado = 'proximo';  $score += 2; $motivos.Add("vence en $dias d") }
      else                  { $estado = 'futuro' }
    }
    $respondido = ($m.LastVerbExecuted -eq 102 -or $m.LastVerbExecuted -eq 103)   # se completa con enviados al agrupar
    if ($forz -ge 0) { $motivos.Add('urgencia fijada por regla: ' + $niveles[$forz]) }

    $res.Add([pscustomobject][ordered]@{
      id = $m.EntryID
      cuerpo = $body.Trim()
      para = ([string]$m.To)
      nadj = [int]$m.Attachments.Count
      carpeta = [string]$folder.Name
      carpeta_ruta = $ruta
      asunto = $asunto
      remitente = [string]$m.SenderName
      tema = $(if ($tema) { $tema } else { [string]$folder.Name })
      tema_origen = $(if ($tema) { 'regla' } else { 'carpeta' })
      recibido = $rec.ToString('s')
      leido = (-not $m.UnRead)
      respondido = $respondido
      fecha_limite = if ($due) { $due.ToString('yyyy-MM-dd') } else { $null }
      fuente_fecha = $fuente
      frase_fecha = $frase
      dias_para_vencer = $dias
      estado_vencimiento = $estado
      urgencia = (NivelFinal $score $forz)
      urgencia_forzada = $(if ($forz -ge 0) { $niveles[$forz] } else { $null })
      puntuacion = $score
      motivos = @($motivos)
      reglas_aplicadas = @($aplicadas)
      mover_a = $moverA
      accionable = $false
      conv = [string]$m.ConversationID
      relativa = [bool]($f -and $f.Rel)
      forz = $forz
    })
  }
}

# --- Agrupar: un item por hilo, y un item por (remitente + fecha explicita) para avisos repetidos ---
$ultimoConv = @{}; $nConv = @{}
foreach ($r in $res) {
  $nConv[$r.conv] = 1 + [int]$nConv[$r.conv]
  if (-not $ultimoConv[$r.conv] -or $r.recibido -gt $ultimoConv[$r.conv]) { $ultimoConv[$r.conv] = $r.recibido }
}
$porConv = @{}
foreach ($r in $res) {
  if (-not $porConv.ContainsKey($r.conv)) { $porConv[$r.conv] = New-Object System.Collections.Generic.List[object] }
  $porConv[$r.conv].Add($r)
}
$grupos = $res | Group-Object { if ($_.fecha_limite -and -not $_.relativa -and $_.fuente_fecha -eq 'texto') { $_.remitente + '|' + $_.fecha_limite } else { $_.conv } }
$final = New-Object System.Collections.Generic.List[object]
foreach ($g in $grupos) {
  $rep = $g.Group | Sort-Object @{e='puntuacion';desc=$true}, @{e='recibido';desc=$true} | Select-Object -First 1
  # Si el hilo siguio activo despues de la fecha, probablemente ya se atendio: baja la urgencia.
  $hiloCont = $false
  if ($rep.fecha_limite -and $nConv[$rep.conv] -gt 1 -and $ultimoConv[$rep.conv].Substring(0, 10) -gt $rep.fecha_limite) { $hiloCont = $true }
  if ($hiloCont -and $rep.estado_vencimiento -in 'vencido', 'hoy') {
    $rep.puntuacion -= 3
    $rep.motivos = @($rep.motivos) + 'hilo con mensajes posteriores a la fecha (posible resuelto)'
  }
  # Respondido = tu ultimo envio en el hilo es posterior al ultimo mensaje recibido (o Outlook lo marco como respondido).
  $rep.respondido = [bool]($rep.respondido -or ($enviados[$rep.conv] -and $enviados[$rep.conv] -gt $ultimoConv[$rep.conv]))
  if ($rep.respondido -and $rep.puntuacion -gt 0) {
    $rep.puntuacion = [Math]::Max(0, $rep.puntuacion - 2)
    $rep.motivos = @($rep.motivos) + 'ya respondido por ti'
  }
  Recalc $rep
  $rep.accionable = ($rep.estado_vencimiento -in 'vencido', 'hoy', 'proximo') -or ($rep.urgencia -ne 'baja')
  # Mensajes del hilo (recibidos + tus respuestas enviadas) para mostrarlos anidados, mas recientes primero.
  $msgs = New-Object System.Collections.Generic.List[object]
  foreach ($x in $porConv[$rep.conv]) {
    $msgs.Add([pscustomobject][ordered]@{ id = $x.id; tipo = 'recibido'; de = $x.remitente; para = $x.para; recibido = $x.recibido; asunto = $x.asunto; leido = $x.leido; adjuntos = $x.nadj; cuerpo = $x.cuerpo })
  }
  if ($envObjs.ContainsKey($rep.conv)) {
    $nEnv = 0
    foreach ($se in $envObjs[$rep.conv]) {
      if ($nEnv -ge 10) { break }
      $nEnv++
      $msgs.Add([pscustomobject][ordered]@{ id = [string]$se.EntryID; tipo = 'enviado'; de = 'Yo'; para = [string]$se.To; recibido = $se.SentOn.ToString('s'); asunto = [string]$se.Subject; leido = $true; adjuntos = [int]$se.Attachments.Count; cuerpo = (CuerpoLimpio $se.Body) })
    }
  }
  $mensajes = @($msgs | Sort-Object recibido -Descending | Select-Object -First 40)
  $rep | Add-Member -NotePropertyName mensajes_hilo -NotePropertyValue $mensajes.Count
  $rep | Add-Member -NotePropertyName hilo_continua -NotePropertyValue $hiloCont
  $rep | Add-Member -NotePropertyName agrupados -NotePropertyValue $g.Count
  $rep | Add-Member -NotePropertyName mensajes -NotePropertyValue $mensajes
  $final.Add(($rep | Select-Object * -ExcludeProperty conv, relativa, forz, cuerpo, para, nadj))
}
$res = $final

$orden = @{ critica = 0; alta = 1; media = 2; baja = 3 }
$ordenado = $res | Sort-Object @{e={$orden[$_.urgencia]}}, @{e={ if ($_.fecha_limite) { $_.fecha_limite } else { '9999' } }}, @{e='recibido';desc=$true}
$doc = [ordered]@{
  generado = (Get-Date).ToString('s')
  carpetas = @($fuentes | ForEach-Object { ([string]$_.FolderPath -replace '^\\\\[^\\]+\\', '') })
  ventana_dias = $ventana
  mensajes_leidos = $leidos
  total = $res.Count
  avisos = @($avisos)
  resumen = [ordered]@{
    urgencia = [ordered]@{ critica = @($res | ? urgencia -eq 'critica').Count; alta = @($res | ? urgencia -eq 'alta').Count; media = @($res | ? urgencia -eq 'media').Count; baja = @($res | ? urgencia -eq 'baja').Count }
    vencimiento = [ordered]@{ vencido = @($res | ? estado_vencimiento -eq 'vencido').Count; vencido_antiguo = @($res | ? estado_vencimiento -eq 'vencido_antiguo').Count; hoy = @($res | ? estado_vencimiento -eq 'hoy').Count; proximo = @($res | ? estado_vencimiento -eq 'proximo').Count; futuro = @($res | ? estado_vencimiento -eq 'futuro').Count; sin_fecha = @($res | ? estado_vencimiento -eq 'sin_fecha').Count }
    accionables = @($res | ? accionable).Count
    sin_responder = @($res | ? { $_.accionable -and -not $_.respondido }).Count
    ruido_descartado = $descartados
    reglas = $conteoReglas
  }
  items = @($ordenado)
}
New-Item -ItemType Directory -Force -Path (Split-Path $Salida) | Out-Null
[IO.File]::WriteAllText($Salida, ($doc | ConvertTo-Json -Depth 7), (New-Object Text.UTF8Encoding $false))
Write-Output ("OK: {0} mensajes -> {1} items -> {2}" -f $leidos, $res.Count, (Resolve-Path $Salida))

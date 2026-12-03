# Arma la planilla de seguimiento SIEMPRE con el mismo formato (6 hojas, colores, listas,
# formulas y graficos) y con los datos de la persona. No trae datos de nadie.
#
#   planilla.ps1 -Datos datos.json -Salida "<ruta>.xlsx"            Excel para la PC
#   planilla.ps1 -Datos datos.json -Salida "<ruta>.xlsx" -ParaGoogle Para subir a Google Sheets
#   planilla.ps1 -Leer "<ruta>.xlsx"                                Devuelve los datos (JSON)
#   planilla.ps1 -Guia                                              Filas de "Respuestas guia" (JSON)
#
# datos.json (ver references/planilla.md):
#   { "titulo": "...", "buzones": ["..."], "temas": ["..."],
#     "correos": [ { "fecha":"2026-11-27", "buzon":"", "nombre":"", "correo":"", "facultad":"",
#                    "modalidad":"", "tema":"", "pidio":"", "prioridad":"", "revision":"",
#                    "estado":"", "respondido":"", "respuesta":"", "notas":"" } ] }
# La hoja "Respuestas guia" se arma sola desde la base (~/.correos-tup/conocimiento).
param([string]$Datos, [string]$Salida, [switch]$ParaGoogle, [string]$Leer, [string]$Base, [switch]$Guia)
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false } catch { }
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$utf8 = New-Object System.Text.UTF8Encoding $false
$hogar = if ($env:CORREOS_TUP_HOME) { $env:CORREOS_TUP_HOME } else { Join-Path $HOME ".correos-tup" }
if (-not $Base) { $Base = Join-Path $hogar "conocimiento" }

# Lo fijo de la planilla
$cols = @(
  @{ t = "Fecha"; k = "fecha"; w = 12 }, @{ t = "Buzón"; k = "buzon"; w = 20 }, @{ t = "Nombre"; k = "nombre"; w = 22 },
  @{ t = "Correo"; k = "correo"; w = 28 }, @{ t = "Facultad"; k = "facultad"; w = 11 }, @{ t = "Modalidad"; k = "modalidad"; w = 13 },
  @{ t = "Tema"; k = "tema"; w = 24 }, @{ t = "Qué pidió"; k = "pidio"; w = 40 }, @{ t = "Prioridad"; k = "prioridad"; w = 12 },
  @{ t = "Revisión"; k = "revision"; w = 14 }, @{ t = "Estado"; k = "estado"; w = 15 }, @{ t = "Respondido"; k = "respondido"; w = 12 },
  @{ t = "Respuesta usada"; k = "respuesta"; w = 30 }, @{ t = "Notas"; k = "notas"; w = 30 })
$modalidades = "Presencial", "Virtual", "No aclara"
$prioridades = "Alta", "Media", "Baja"
$revisiones = "Rápida", "Con cuidado", "Te consulta"
$estados = "Sin responder", "Para revisar", "Enviado", "Derivado", "No requiere"

function Esc([string]$s) { [Security.SecurityElement]::Escape($s) }
function Letra([int]$n) { $s = ""; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [string][char](65 + $m) + $s; $n = [int][math]::Floor(($n - 1) / 26) }; $s }
function Serial($fecha) {
  if (-not $fecha) { return $null }
  $d = [datetime]::MinValue
  foreach ($f in 'yyyy-MM-dd', 'dd/MM/yyyy', 'd/M/yyyy') { if ([datetime]::TryParseExact([string]$fecha, $f, $null, 'None', [ref]$d)) { return [int]$d.ToOADate() } }
  return $null
}

# ---------- LEER una planilla de Excel (la que dejo este script o la que guardo Excel) ----------
function Leer-Xlsx([string]$ruta) {
  $zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path $ruta))
  try {
    function Texto($nombre) { $e = $zip.GetEntry($nombre); if (-not $e) { return $null }; $r = New-Object IO.StreamReader($e.Open(), $utf8); try { $r.ReadToEnd() } finally { $r.Close() } }
    $ns = @{ m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships" }
    $comp = @()
    $ss = Texto "xl/sharedStrings.xml"
    if ($ss) { $comp = @(([xml]$ss).sst.si | ForEach-Object { ($_.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "" }) }
    $wb = [xml](Texto "xl/workbook.xml"); $rels = [xml](Texto "xl/_rels/workbook.xml.rels")
    function Hoja($nombre) {
      $h = $wb.workbook.sheets.sheet | Where-Object { $_.name -eq $nombre }
      if (-not $h) { return @{} }
      $rid = $h.GetAttribute("id", $ns.r)
      $dest = ($rels.Relationships.Relationship | Where-Object { $_.Id -eq $rid }).Target -replace '^/xl/', '' -replace '^/', ''
      $x = [xml](Texto ("xl/" + $dest))
      $celdas = @{}
      foreach ($c in $x.SelectNodes("//*[local-name()='c']")) {
        $v = $c.SelectSingleNode("*[local-name()='v']"); $is = $c.SelectSingleNode("*[local-name()='is']")
        $val = if ($c.t -eq "s" -and $v) { $comp[[int]$v.InnerText] } elseif ($c.t -eq "inlineStr" -and $is) { ($is.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join "" } elseif ($v) { $v.InnerText } else { $null }
        if ($null -ne $val -and $val -ne "") { $celdas[$c.r] = $val }
      }
      $celdas
    }
    $seg = Hoja "Seguimiento"; $opc = Hoja "Opciones"
    function Fecha($v) { if ($v -match '^\d+(\.\d+)?$') { [datetime]::FromOADate([double]$v).ToString('yyyy-MM-dd') } else { $v } }
    $correos = @()
    $maxFila = ($seg.Keys | ForEach-Object { [int]($_ -replace '^[A-Z]+', '') } | Measure-Object -Maximum).Maximum
    for ($f = 5; $f -le $maxFila; $f++) {
      $hay = $false; for ($i = 0; $i -lt $cols.Count; $i++) { if ($seg["$(Letra ($i + 1))$f"]) { $hay = $true; break } }
      if (-not $hay) { continue }
      $o = [ordered]@{}
      for ($i = 0; $i -lt $cols.Count; $i++) { $v = $seg["$(Letra ($i + 1))$f"]; if ($cols[$i].k -in 'fecha', 'respondido') { $v = Fecha $v }; $o[$cols[$i].k] = [string]$v }
      $correos += [pscustomobject]$o
    }
    $lista = { param($col) @(for ($f = 5; $f -lt 200; $f++) { if ($opc["$col$f"]) { $opc["$col$f"] } }) }
    [ordered]@{ titulo = [IO.Path]::GetFileNameWithoutExtension($ruta); buzones = & $lista "A"; temas = & $lista "C"; correos = $correos }
  } finally { $zip.Dispose() }
}

if ($Leer) {
  if (-not (Test-Path $Leer)) { Write-Output "NO EXISTE: $Leer"; exit 1 }
  try { Leer-Xlsx $Leer | ConvertTo-Json -Depth 5 } catch { Write-Output "NO SE PUDO LEER: $($_.Exception.Message). Si esta abierta en Excel, cerrala y volve a intentar."; exit 1 }
  exit 0
}

# ---------- LEER la base de respuestas (una fila por pregunta) ----------
function Leer-Base {
  $filas = @()
  if (-not (Test-Path $Base)) { return $filas }
  foreach ($a in Get-ChildItem $Base -Recurse -Filter *.md | Sort-Object FullName) {
    $txt = [IO.File]::ReadAllText($a.FullName, $utf8) -replace '(?s)<!--.*?-->', ''
    $tema = if ($txt -match '(?m)^#\s+Tema:\s*(.+)$') { $Matches[1].Trim() } else { $a.BaseName }
    $sede = if ($a.Directory.FullName -ne (Resolve-Path $Base).Path) { $a.Directory.Name } else { "" }
    foreach ($sec in ($txt -split '(?m)^##\s+') | Select-Object -Skip 1) {
      $lineas = $sec -split "`r?`n"; $preg = $lineas[0].Trim()
      if ($preg -match '^(Índice|Indice)$' -or -not $preg) { continue }
      $campos = @{}; $actual = $null
      foreach ($l in $lineas | Select-Object -Skip 1) {
        if ($l -match '^- \*\*(.+?):\*\*\s*(.*)$') { $actual = $Matches[1]; $campos[$actual] = $Matches[2].Trim() }
        elseif ($l -match '^---') { $actual = $null }
        elseif ($actual -and $l.Trim()) { $campos[$actual] = ($campos[$actual] + "`n" + $l.Trim()).Trim() }
      }
      $filas += [pscustomobject]@{ tema = $tema; pregunta = $preg; respuesta = [string]$campos["Respuesta"]
        ambito = $(if ($campos["Ámbito"]) { $campos["Ámbito"] } else { $sede }); derivar = [string]$campos["Derivar a"]
        vigencia = [string]$campos["Vigencia"]; validado = [string]$campos["Validado"] }
    }
  }
  $filas
}

if ($Guia) { ConvertTo-Json -Depth 3 @(Leer-Base | ForEach-Object { ,@($_.tema, $_.pregunta, $_.respuesta, $_.ambito, $_.derivar, $_.vigencia, $_.validado) }); exit 0 }

# ---------- ARMAR ----------
if (-not $Datos -or -not $Salida) { Write-Output "Uso: planilla.ps1 -Datos datos.json -Salida planilla.xlsx [-ParaGoogle] | -Leer planilla.xlsx"; exit 2 }
$d = [IO.File]::ReadAllText((Resolve-Path $Datos), $utf8) | ConvertFrom-Json
$buzones = @($d.buzones | Where-Object { $_ }); $temas = @($d.temas | Where-Object { $_ })
$correos = @($d.correos | Where-Object { $_ } | Sort-Object @{ e = { [int](Serial $_.fecha) } } -Descending)
foreach ($c in $correos) { if ($c.buzon -and $buzones -notcontains $c.buzon) { $buzones += $c.buzon }; if ($c.tema -and $temas -notcontains $c.tema) { $temas += $c.tema } }
if (-not $temas) { $temas = @("Consultas") }
$filasGuia = @(Leer-Base)

# Estilos (indices de cellXfs, ver styles.xml abajo)
$S = @{ titulo = 1; expl = 2; enc = 3; dato = 4; ajuste = 5; fecha = 6; dias = 7; pct = 8; dec = 9; seccion = 10; negrita = 11; selector = 12; encGris = 13; numero = 14 }

# Cada hoja se arma como diccionario fila -> lista de celdas
function Nueva-Hoja { @{ filas = @{}; cols = @(); extra = @{} } }
function Celda($h, [string]$ref, $valor, [int]$estilo = 0, [switch]$Formula, [switch]$Numero) {
  $null = $ref -match '^([A-Z]+)(\d+)$'; $f = [int]$Matches[2]; $col = 0; foreach ($ch in $Matches[1].ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
  $x = if ($Formula) { "<c r=""$ref"" s=""$estilo""><f>$(Esc $valor)</f></c>" }
       elseif ($Numero) { if ($null -eq $valor -or $valor -eq "") { "<c r=""$ref"" s=""$estilo""/>" } else { "<c r=""$ref"" s=""$estilo""><v>$valor</v></c>" } }
       elseif ($null -eq $valor -or $valor -eq "") { "<c r=""$ref"" s=""$estilo""/>" }
       else { "<c r=""$ref"" s=""$estilo"" t=""inlineStr""><is><t xml:space=""preserve"">$(Esc ([string]$valor))</t></is></c>" }
  if (-not $h.filas.ContainsKey($f)) { $h.filas[$f] = New-Object System.Collections.ArrayList }
  [void]$h.filas[$f].Add([pscustomobject]@{ n = $col; x = $x })
}
function Xml-Hoja($h, [int]$congelar = 0, [switch]$SinGrilla) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
  if ($h.extra.tab) { [void]$sb.Append("<sheetPr><tabColor rgb=""FF$($h.extra.tab)""/></sheetPr>") }
  [void]$sb.Append("<sheetViews><sheetView workbookViewId=""0""$(if ($SinGrilla) { ' showGridLines="0"' })>")
  if ($congelar) { [void]$sb.Append("<pane ySplit=""$congelar"" topLeftCell=""A$($congelar + 1)"" activePane=""bottomLeft"" state=""frozen""/>") }
  [void]$sb.Append('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>')
  if ($h.cols.Count) { [void]$sb.Append('<cols>'); $i = 0; foreach ($w in $h.cols) { $i++; $oc = if ($h.extra.ocultas -contains $i) { ' hidden="1"' } else { '' }; $ec = if ($h.extra.estiloCol -and $h.extra.estiloCol[$i]) { " style=""$($h.extra.estiloCol[$i])""" } else { '' }; [void]$sb.Append("<col min=""$i"" max=""$i"" width=""$w"" customWidth=""1""$oc$ec/>") }; [void]$sb.Append('</cols>') }
  [void]$sb.Append('<sheetData>')
  foreach ($f in ($h.filas.Keys | Sort-Object)) {
    $alto = if ($h.extra.altos -and $h.extra.altos[$f]) { " ht=""$($h.extra.altos[$f])"" customHeight=""1""" } else { "" }
    [void]$sb.Append("<row r=""$f""$alto>"); foreach ($c in @($h.filas[$f] | Sort-Object n)) { [void]$sb.Append($c.x) }; [void]$sb.Append('</row>')
  }
  [void]$sb.Append('</sheetData>')
  if ($h.extra.filtro) { [void]$sb.Append("<autoFilter ref=""$($h.extra.filtro)""/>") }
  foreach ($cf in $h.extra.cf) { [void]$sb.Append($cf) }
  if ($h.extra.valid) { [void]$sb.Append("<dataValidations count=""$($h.extra.valid.Count)"">"); foreach ($v in $h.extra.valid) { [void]$sb.Append("<dataValidation type=""list"" allowBlank=""1"" showErrorMessage=""1"" sqref=""$($v[0])""><formula1>$(Esc $v[1])</formula1></dataValidation>") }; [void]$sb.Append('</dataValidations>') }
  [void]$sb.Append('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>')
  if ($h.extra.dibujo) { [void]$sb.Append('<drawing r:id="rId1"/>') }
  [void]$sb.Append('</worksheet>'); $sb.ToString()
}
function Titulo($h, [string]$t, [string]$e) { Celda $h "A1" $t $S.titulo; Celda $h "A2" $e $S.expl; $h.extra.altos = @{ 1 = 26 } }

# Colores de las etiquetas (fondo, letra) = dxf en styles.xml
$dxf = @{ rojo = 0; amarillo = 1; gris = 2; verde = 3; naranja = 4; sinresp = 5; pararev = 6; lila = 7 }
$colorDe = @{ "Alta" = "rojo"; "Media" = "amarillo"; "Baja" = "gris"; "Rápida" = "verde"; "Con cuidado" = "amarillo"; "Te consulta" = "naranja"
  "Sin responder" = "sinresp"; "Para revisar" = "pararev"; "Enviado" = "verde"; "Derivado" = "lila"; "No requiere" = "gris" }
$global:prio = 0
function Prio { $global:prio++; $global:prio }
function Etiquetas([string]$rango, [string[]]$valores) {
  $x = "<conditionalFormatting sqref=""$rango"">"
  foreach ($v in $valores) { $global:prio++; $x += "<cfRule type=""cellIs"" dxfId=""$($dxf[$colorDe[$v]])"" priority=""$global:prio"" operator=""equal""><formula>""$(Esc $v)""</formula></cfRule>" }
  $x + "</conditionalFormatting>"
}

$ultima = [math]::Max(5, 4 + $correos.Count)   # ultima fila con datos (las listas llegan solo hasta aca)
$nB = [math]::Max(30, $buzones.Count + 10); $nT = [math]::Max(40, $temas.Count + 10)

# ===== Seguimiento =====
$seg = Nueva-Hoja; $seg.cols = @($cols | ForEach-Object { $_.w }) + 12; $seg.extra.ocultas = @($cols.Count + 1); $seg.extra.tab = "1F5FA8"
Titulo $seg "Seguimiento de correos" "Un correo por fila, los más nuevos arriba. Buzón dice a qué casilla llegó y Respuesta usada qué respuesta guía se usó. La skill la completa; podés corregir cualquier celda."
for ($i = 0; $i -lt $cols.Count; $i++) { Celda $seg "$(Letra ($i + 1))4" $cols[$i].t $S.enc }
Celda $seg "$(Letra ($cols.Count + 1))4" "Días para responder" $S.enc
$f = 5
foreach ($c in $correos) {
  for ($i = 0; $i -lt $cols.Count; $i++) {
    $k = $cols[$i].k; $ref = "$(Letra ($i + 1))$f"
    if ($k -in 'fecha', 'respondido') { Celda $seg $ref (Serial $c.$k) $S.fecha -Numero }
    else { Celda $seg $ref $c.$k $(if ($k -in 'pidio', 'notas', 'respuesta') { $S.ajuste } else { $S.dato }) }
  }
  Celda $seg "O$f" "IF(L$f="""","""",L$f-A$f)" $S.numero -Formula
  $f++
}
if (-not $correos) { for ($i = 0; $i -lt $cols.Count; $i++) { Celda $seg "$(Letra ($i + 1))5" "" $(if ($i -in 0, 11) { $S.fecha } else { $S.dato }) } }
$seg.extra.filtro = "A4:N$ultima"
$seg.extra.valid = @(@("B5:B$ultima", "Opciones!`$A`$5:`$A`$$nB"), @("F5:F$ultima", "Opciones!`$B`$5:`$B`$7"), @("G5:G$ultima", "Opciones!`$C`$5:`$C`$$nT"),
  @("I5:I$ultima", "Opciones!`$D`$5:`$D`$7"), @("J5:J$ultima", "Opciones!`$E`$5:`$E`$7"), @("K5:K$ultima", "Opciones!`$F`$5:`$F`$9"))
$seg.extra.cf = @((Etiquetas "I5:I5000" $prioridades), (Etiquetas "J5:J5000" $revisiones), (Etiquetas "K5:K5000" $estados))

# ===== Pendientes =====
$pen = Nueva-Hoja; $pen.cols = @(14) + @($cols | ForEach-Object { $_.w }); $pen.extra.tab = "E08A2E"
Titulo $pen "Correos pendientes" "Lo que falta responder o espera tu OK, de todos los buzones, lo más nuevo arriba. Días esperando: verde hasta 1 día, amarillo 2 o 3, rojo 4 o más."
Celda $pen "A4" "Días esperando" $S.enc
for ($i = 0; $i -lt $cols.Count; $i++) { Celda $pen "$(Letra ($i + 2))4" $cols[$i].t $S.enc }
if ($ParaGoogle) {
  # En Google Sheets se arma sola con FILTER y queda siempre al dia. Google trae estas dos
  # formulas pero no las calcula hasta que se vuelven a escribir: la skill las reescribe con el
  # conector (references/planilla.md, "Crearla en Google Sheets").
  Celda $pen "A5" "IFERROR(SORT(FILTER(TODAY()-Seguimiento!A5:A,(Seguimiento!K5:K=Opciones!F5)+(Seguimiento!K5:K=Opciones!F6)),1,TRUE),"""")" $S.dias -Formula
  Celda $pen "B5" "IFERROR(SORT(FILTER(Seguimiento!A5:N,(Seguimiento!K5:K=Opciones!F5)+(Seguimiento!K5:K=Opciones!F6)),1,FALSE),""No hay correos pendientes"")" $S.fecha -Formula
  $pen.extra.estiloCol = @{ 1 = $S.dias; 2 = $S.fecha; 13 = $S.fecha }
} else {
  # En Excel la escribe este script cada vez que se actualiza (sirve en cualquier Excel)
  $pend = @($correos | Where-Object { $_.estado -in 'Sin responder', 'Para revisar' })
  $f = 5
  foreach ($c in $pend) {
    Celda $pen "A$f" "IF(B$f="""","""",TODAY()-B$f)" $S.dias -Formula
    for ($i = 0; $i -lt $cols.Count; $i++) {
      $k = $cols[$i].k; $ref = "$(Letra ($i + 2))$f"
      if ($k -in 'fecha', 'respondido') { Celda $pen $ref (Serial $c.$k) $S.fecha -Numero } else { Celda $pen $ref $c.$k $(if ($k -in 'pidio', 'notas', 'respuesta') { $S.ajuste } else { $S.dato }) }
    }
    $f++
  }
  if (-not $pend) { Celda $pen "B5" "No hay correos pendientes" $S.dato }
}
$pen.extra.cf = @(
  "<conditionalFormatting sqref=""A5:A5000""><cfRule type=""expression"" dxfId=""$($dxf.rojo)"" priority=""$(Prio)""><formula>AND(ISNUMBER(`$A5),`$A5&gt;=4)</formula></cfRule><cfRule type=""expression"" dxfId=""$($dxf.amarillo)"" priority=""$(Prio)""><formula>AND(ISNUMBER(`$A5),`$A5&gt;=2,`$A5&lt;=3)</formula></cfRule><cfRule type=""expression"" dxfId=""$($dxf.verde)"" priority=""$(Prio)""><formula>AND(ISNUMBER(`$A5),`$A5&lt;=1)</formula></cfRule></conditionalFormatting>",
  (Etiquetas "J5:J5000" $prioridades), (Etiquetas "K5:K5000" $revisiones), (Etiquetas "L5:L5000" $estados))

# ===== Resumen =====
$res = Nueva-Hoja; $res.cols = @(34, 14, 52, 3, 12, 12, 12, 12, 12, 12, 12, 12); $res.extra.tab = "2E7D4F"
Titulo $res "Resumen de correos" "Se calcula solo con la hoja Seguimiento. Elegí abajo qué buzón mirar; con Todos se suman todos los buzones."
Celda $res "A4" "Buzón que se muestra" $S.negrita; Celda $res "B4" "Todos" $S.selector; Celda $res "C4" "← tocá la celda para elegir otro buzón" $S.expl
$res.extra.valid = @(, @("B4", "Opciones!`$H`$5:`$H`$$nB"))
$rB = 'Seguimiento!$B$5:$B$5000'; $rK = 'Seguimiento!$K$5:$K$5000'; $rI = 'Opciones!$I$5'
Celda $res "A6" "Cómo viene el correo" $S.seccion; Celda $res "A7" "Cuántos correos llegaron y cuántos faltan responder en el buzón elegido." $S.expl
Celda $res "A8" "Indicador" $S.enc; Celda $res "B8" "Valor" $S.enc; Celda $res "C8" "Qué significa" $S.enc
$ind = @(
  @("Correos registrados", "COUNTIFS($rB,$rI)", $S.numero, "Todos los correos anotados en Seguimiento."),
  @("Sin responder", "COUNTIFS($rB,$rI,$rK,Opciones!`$F`$5)", $S.numero, "Todavía nadie los atendió."),
  @("Para revisar", "COUNTIFS($rB,$rI,$rK,Opciones!`$F`$6)", $S.numero, "La respuesta está armada y espera tu OK."),
  @("Respondidos", "COUNTIFS($rB,$rI,$rK,Opciones!`$F`$7)+COUNTIFS($rB,$rI,$rK,Opciones!`$F`$8)+COUNTIFS($rB,$rI,$rK,Opciones!`$F`$9)", $S.numero, "Enviados, derivados o que no necesitaban respuesta."),
  @("Porcentaje respondido", "IF(B9=0,0,B12/B9)", $S.pct, "Qué parte del total ya está resuelta."),
  @("Prioridad alta sin resolver", "COUNTIFS($rB,$rI,Seguimiento!`$I`$5:`$I`$5000,Opciones!`$D`$5,$rK,Opciones!`$F`$5)+COUNTIFS($rB,$rI,Seguimiento!`$I`$5:`$I`$5000,Opciones!`$D`$5,$rK,Opciones!`$F`$6)", $S.numero, "Los urgentes que todavía faltan: conviene empezar por estos."),
  @("Días promedio para responder", "IFERROR(AVERAGEIFS(Seguimiento!`$O`$5:`$O`$5000,$rB,$rI),""Sin datos todavía"")", $S.dec, "Cuánto se tarda en promedio desde que llega un correo hasta que se responde."),
  @("Correo sin responder más antiguo", "IF(COUNTIFS($rB,$rI,$rK,Opciones!`$F`$5)=0,""Ninguno"",_xlfn.MINIFS(Seguimiento!`$A`$5:`$A`$5000,$rK,Opciones!`$F`$5,$rB,$rI))", $S.fecha, "Fecha del que más tiempo lleva esperando una respuesta."))
$f = 9; foreach ($x in $ind) { Celda $res "A$f" $x[0] $S.dato; Celda $res "B$f" $x[1] $x[2] -Formula; Celda $res "C$f" $x[3] $S.ajuste; $f++ }
Celda $res "A18" "Correos por estado" $S.seccion; Celda $res "A19" "En qué situación está cada correo del buzón elegido." $S.expl
Celda $res "A20" "Estado" $S.enc; Celda $res "B20" "Correos" $S.enc
for ($j = 0; $j -lt 5; $j++) { $r = 21 + $j; Celda $res "A$r" "Opciones!F$(5 + $j)" $S.dato -Formula; Celda $res "B$r" "COUNTIFS($rB,$rI,$rK,A$r)" $S.numero -Formula }
Celda $res "A27" "Correos por tema" $S.seccion; Celda $res "A28" "Qué temas llegan más y cuántos faltan resolver (pendientes: sin responder y para revisar)." $S.expl
Celda $res "A29" "Tema" $S.enc; Celda $res "B29" "Correos" $S.enc; Celda $res "C29" "Pendientes" $S.enc
$rTema = 'Seguimiento!$G$5:$G$5000'
for ($j = 0; $j -lt $temas.Count; $j++) { $r = 30 + $j; Celda $res "A$r" "Opciones!C$(5 + $j)" $S.dato -Formula; Celda $res "B$r" "COUNTIFS($rB,$rI,$rTema,A$r)" $S.numero -Formula; Celda $res "C$r" "COUNTIFS($rB,$rI,$rTema,A$r,$rK,Opciones!`$F`$5)+COUNTIFS($rB,$rI,$rTema,A$r,$rK,Opciones!`$F`$6)" $S.numero -Formula }
$finTema = 29 + $temas.Count; $p = $finTema + 3
Celda $res "A$p" "Correos por prioridad" $S.seccion; Celda $res "A$($p + 1)" "Cuántos urgentes hay y cuántos de cada prioridad ya se resolvieron." $S.expl
Celda $res "A$($p + 2)" "Prioridad" $S.enc; Celda $res "B$($p + 2)" "Resueltos" $S.enc; Celda $res "C$($p + 2)" "Pendientes" $S.enc
$rP = 'Seguimiento!$I$5:$I$5000'
for ($j = 0; $j -lt 3; $j++) { $r = $p + 3 + $j; Celda $res "A$r" "Opciones!D$(5 + $j)" $S.dato -Formula; Celda $res "C$r" "COUNTIFS($rB,$rI,$rP,A$r,$rK,Opciones!`$F`$5)+COUNTIFS($rB,$rI,$rP,A$r,$rK,Opciones!`$F`$6)" $S.numero -Formula; Celda $res "B$r" "COUNTIFS($rB,$rI,$rP,A$r)-C$r" $S.numero -Formula }
$res.extra.dibujo = $true
$res.extra.altos[1] = 26

# ===== Respuestas guia =====
$rg = Nueva-Hoja; $rg.cols = @(22, 34, 70, 12, 24, 22, 22); $rg.extra.tab = "7A5CC2"
Titulo $rg "Respuestas guía" "Las respuestas tipo que validaste, por tema. Se actualiza sola desde tu base de respuestas cada vez que cambia. En Seguimiento, Respuesta usada dice cuál se usó en cada correo."
$enc = "Tema", "Pregunta o pedido", "Respuesta guía", "Ámbito", "Derivar a", "Vigencia", "Validada"
for ($i = 0; $i -lt $enc.Count; $i++) { Celda $rg "$(Letra ($i + 1))4" $enc[$i] $S.enc }
$f = 5
foreach ($b in $filasGuia) { $i = 1; foreach ($k in 'tema', 'pregunta', 'respuesta', 'ambito', 'derivar', 'vigencia', 'validado') { Celda $rg "$(Letra $i)$f" $b.$k $(if ($k -in 'respuesta', 'pregunta', 'derivar', 'vigencia') { $S.ajuste } else { $S.dato }); $i++ }; $f++ }
if (-not $filasGuia) { Celda $rg "A5" "Todavía no hay respuestas guía. Se cargan cuando armás la base (opción 'Armar o revisar las respuestas guía')." $S.expl }

# ===== Como usarla =====
$cu = Nueva-Hoja; $cu.cols = @(20, 20, 90); $cu.extra.tab = "6B7584"
Titulo $cu "Cómo usar esta planilla" "Sirve para saber qué correos llegaron, cuáles faltan responder y cómo viene el trabajo en cada buzón. La completa la skill de correos cada vez que le pedís ponerse al día; vos mirás y, si hace falta, corregís."
Celda $cu "A4" "Qué tiene cada hoja" $S.seccion; Celda $cu "A5" "Cada pestaña de abajo cumple una función distinta." $S.expl
Celda $cu "A6" "Hoja" $S.enc; Celda $cu "B6" "Para qué sirve" $S.enc
$hojas = @(@("Resumen", "Números y gráficos de cómo viene el correo. Arriba elegís qué buzón mirar, o todos juntos."),
  @("Pendientes", "Solo lo que falta responder o revisar, lo más nuevo arriba. Días esperando dice hace cuánto llegó cada uno."),
  @("Seguimiento", "Todos los correos, uno por fila: a qué buzón llegó, quién escribió, qué pidió, en qué estado está y qué respuesta guía se usó."),
  @("Respuestas guía", "Las respuestas tipo que validaste, por tema. Se actualiza sola desde tu base de respuestas."),
  @("Opciones", "Lo que se puede elegir en las listas desplegables. Acá se suma un tema o un buzón nuevo."))
$f = 7; foreach ($x in $hojas) { Celda $cu "A$f" $x[0] $S.negrita; Celda $cu "B$f" $x[1] $S.ajuste; $f++ }
Celda $cu "A13" "Qué significa cada opción" $S.seccion; Celda $cu "A14" "Así se usan las columnas que se eligen de una lista." $S.expl
Celda $cu "A15" "Columna" $S.enc; Celda $cu "B15" "Opción" $S.enc; Celda $cu "C15" "Qué significa" $S.enc
$sig = @(@("Prioridad", "Alta", "Tiene fecha límite, dice que es urgente, la persona está molesta o escribió varias veces."), @("Prioridad", "Media", "Consulta normal, sin apuro especial."), @("Prioridad", "Baja", "Avisos o consultas que pueden esperar."),
  @("Revisión", "Rápida", "Respuesta de siempre, con un dato que no cambia. Una mirada y listo."), @("Revisión", "Con cuidado", "Tiene una fecha, un monto o depende de la facultad. Leela bien antes de dar el OK."), @("Revisión", "Te consulta", "Reclamo, caso particular o algo que no está en las respuestas guía: la skill te pregunta qué contestar."),
  @("Estado", "Sin responder", "Todavía no se hizo nada."), @("Estado", "Para revisar", "La respuesta está armada y espera tu OK."), @("Estado", "Enviado", "Ya se respondió."), @("Estado", "Derivado", "Se pasó a otra persona u oficina (a quién, en Notas)."), @("Estado", "No requiere", "No hace falta contestar, por ejemplo un aviso o un gracias."))
$f = 16; foreach ($x in $sig) { Celda $cu "A$f" $x[0] $S.negrita; Celda $cu "B$f" $x[1] $S.dato; Celda $cu "C$f" $x[2] $S.ajuste; $f++ }
$cu.extra.cf = @(Etiquetas "B16:B26" ($prioridades + $revisiones + $estados))

# ===== Opciones =====
$op = Nueva-Hoja; $op.cols = @(24, 14, 28, 12, 14, 15, 3, 24, 30); $op.extra.tab = "6B7584"
Titulo $op "Opciones de las listas desplegables" "Es lo que se puede elegir en Seguimiento. Si agregás algo acá (un tema o un buzón nuevo), aparece en las listas. No borres los títulos de la fila 4."
$listas = @(@("Buzón", $buzones), @("Modalidad", $modalidades), @("Tema", $temas), @("Prioridad", $prioridades), @("Revisión", $revisiones), @("Estado", $estados))
for ($i = 0; $i -lt $listas.Count; $i++) { $l = Letra ($i + 1); Celda $op "${l}4" $listas[$i][0] $S.enc; $f = 5; foreach ($v in $listas[$i][1]) { Celda $op "$l$f" $v $S.dato; $f++ } }
Celda $op "H4" "Para elegir en el Resumen" $S.enc; Celda $op "H5" "Todos" $S.dato
for ($j = 0; $j -lt ($nB - 5); $j++) { $r = 6 + $j; Celda $op "H$r" "IF(A$($r - 1)="""","""",A$($r - 1))" $S.dato -Formula }
Celda $op "I4" "Buzón que usa el Resumen (se calcula solo)" $S.encGris; Celda $op "I5" "IF(Resumen!B4=""Todos"",""*"",Resumen!B4)" $S.expl -Formula

# ---------- Graficos del Resumen ----------
function Rich([string]$t) { "<c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz=""1200"" b=""1""/></a:pPr><a:r><a:rPr lang=""es-AR"" sz=""1200"" b=""1""/><a:t>$(Esc $t)</a:t></a:r></a:p></c:rich></c:tx>" }
function Relleno([string]$c) { "<c:spPr><a:solidFill><a:srgbClr val=""$c""/></a:solidFill></c:spPr>" }
$etq = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
function Serie([int]$n, [string]$nombreRef, [string]$catRef, [string]$valRef, [string]$color, [string[]]$puntos, [switch]$Etiquetas) {
  $x = "<c:ser><c:idx val=""$n""/><c:order val=""$n""/><c:tx><c:strRef><c:f>$nombreRef</c:f></c:strRef></c:tx>$(Relleno $color)<c:invertIfNegative val=""0""/>"
  for ($k = 0; $k -lt $puntos.Count; $k++) { $x += "<c:dPt><c:idx val=""$k""/><c:invertIfNegative val=""0""/><c:bubble3D val=""0""/>$(Relleno $puntos[$k])</c:dPt>" }
  if ($Etiquetas) { $x += $etq }
  $x + "<c:cat><c:strRef><c:f>$catRef</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>$valRef</c:f></c:numRef></c:val></c:ser>"
}
function Grafico([string]$titulo, [string]$dir, [string]$grupo, [string]$series, [bool]$leyenda) {
  $sup = if ($grupo -eq "stacked") { '<c:overlap val="100"/>' } else { '' }
  $catPos = if ($dir -eq "bar") { "l" } else { "b" }; $valPos = if ($dir -eq "bar") { "b" } else { "l" }
  $orient = if ($dir -eq "bar") { "maxMin" } else { "minMax" }
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>' +
  "<c:title>$(Rich $titulo)<c:overlay val=""0""/></c:title><c:autoTitleDeleted val=""0""/><c:plotArea><c:layout/><c:barChart><c:barDir val=""$dir""/><c:grouping val=""$grupo""/><c:varyColors val=""0""/>$series<c:gapWidth val=""60""/>$sup<c:axId val=""1001""/><c:axId val=""1002""/></c:barChart>" +
  "<c:catAx><c:axId val=""1001""/><c:scaling><c:orientation val=""$orient""/></c:scaling><c:delete val=""0""/><c:axPos val=""$catPos""/><c:numFmt formatCode=""General"" sourceLinked=""0""/><c:majorTickMark val=""none""/><c:minorTickMark val=""none""/><c:tickLblPos val=""nextTo""/><c:crossAx val=""1002""/><c:crosses val=""autoZero""/><c:auto val=""1""/><c:lblAlgn val=""ctr""/><c:lblOffset val=""100""/><c:noMultiLvlLbl val=""0""/></c:catAx>" +
  "<c:valAx><c:axId val=""1002""/><c:scaling><c:orientation val=""minMax""/></c:scaling><c:delete val=""0""/><c:axPos val=""$valPos""/><c:majorGridlines><c:spPr><a:ln w=""6350""><a:solidFill><a:srgbClr val=""E1E5EA""/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode=""General"" sourceLinked=""0""/><c:majorTickMark val=""none""/><c:minorTickMark val=""none""/><c:tickLblPos val=""nextTo""/><c:crossAx val=""1001""/><c:crosses val=""autoZero""/><c:crossBetween val=""between""/></c:valAx></c:plotArea>" +
  $(if ($leyenda) { '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' } else { '' }) + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>'
}
$coloresEstado = "ED9933", "4C8CE5", "33994C", "8C66CC", "99A0A8"
$g1 = Grafico "Correos por estado" "bar" "clustered" (Serie 0 'Resumen!$B$20' 'Resumen!$A$21:$A$25' 'Resumen!$B$21:$B$25' "1F5FA8" $coloresEstado -Etiquetas) $false
$g2 = Grafico "Correos y pendientes por tema" "col" "clustered" ((Serie 0 'Resumen!$B$29' "Resumen!`$A`$30:`$A`$$finTema" "Resumen!`$B`$30:`$B`$$finTema" "1F5FA8" @()) + (Serie 1 'Resumen!$C$29' "Resumen!`$A`$30:`$A`$$finTema" "Resumen!`$C`$30:`$C`$$finTema" "F29933" @())) $true
$pr = $p + 3; $pf = $p + 5
$g3 = Grafico "Resueltos y pendientes por prioridad" "bar" "stacked" ((Serie 0 "Resumen!`$B`$$($p + 2)" "Resumen!`$A`$${pr}:`$A`$$pf" "Resumen!`$B`$${pr}:`$B`$$pf" "197F44" @()) + (Serie 1 "Resumen!`$C`$$($p + 2)" "Resumen!`$A`$${pr}:`$A`$$pf" "Resumen!`$C`$${pr}:`$C`$$pf" "D84C4C" @())) $true
function Ancla([int]$n, [int]$desde, [int]$hasta) {
  "<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$desde</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$hasta</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""""><xdr:nvGraphicFramePr><xdr:cNvPr id=""$($n + 1)"" name=""Grafico $n""/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=""0"" y=""0""/><a:ext cx=""0"" cy=""0""/></xdr:xfrm><a:graphic><a:graphicData uri=""http://schemas.openxmlformats.org/drawingml/2006/chart""><c:chart xmlns:c=""http://schemas.openxmlformats.org/drawingml/2006/chart"" r:id=""rId$n""/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
}
$hastaTema = [math]::Max(36, $finTema + 1)
$dibujo = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  (Ancla 1 3 17) + (Ancla 2 18 $hastaTema) + (Ancla 3 ($hastaTema + 1) ($hastaTema + 15)) + '</xdr:wsDr>'

# ---------- Estilos ----------
$estilos = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="3"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="[=0]&quot;Hoy&quot;;[=1]&quot;1 día&quot;;0&quot; días&quot;"/><numFmt numFmtId="166" formatCode="0.0"/></numFmts>
<fonts count="7">
<font><sz val="10"/><color rgb="FF1F2937"/><name val="Arial"/></font>
<font><b/><sz val="16"/><color rgb="FF1F5FA8"/><name val="Arial"/></font>
<font><i/><sz val="10"/><color rgb="FF666D7A"/><name val="Arial"/></font>
<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>
<font><b/><sz val="12"/><color rgb="FF1F5FA8"/><name val="Arial"/></font>
<font><b/><sz val="10"/><color rgb="FF1F2937"/><name val="Arial"/></font>
<font><b/><sz val="10"/><color rgb="FF1F5FA8"/><name val="Arial"/></font>
</fonts>
<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F5FA8"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE0EAF9"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF6B7584"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFD9DEE5"/></left><right style="thin"><color rgb="FFD9DEE5"/></right><top style="thin"><color rgb="FFD9DEE5"/></top><bottom style="thin"><color rgb="FFD9DEE5"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="15">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="165" fontId="5" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="9" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="6" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="8">
<dxf><font><b/><color rgb="FF991919"/></font><fill><patternFill><bgColor rgb="FFF9CCCC"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF7F5900"/></font><fill><patternFill><bgColor rgb="FFFFEDBF"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF4C545B"/></font><fill><patternFill><bgColor rgb="FFE8EDF2"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF196626"/></font><fill><patternFill><bgColor rgb="FFD3EDD8"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF8C3F0C"/></font><fill><patternFill><bgColor rgb="FFF9D8BF"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF8C4C00"/></font><fill><patternFill><bgColor rgb="FFFFE0B2"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF194C99"/></font><fill><patternFill><bgColor rgb="FFD1E2FC"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF59338C"/></font><fill><patternFill><bgColor rgb="FFE5D8F7"/></patternFill></fill></dxf>
</dxfs>
<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'@

# ---------- Empaquetar ----------
$orden = @(@("Resumen", $res, 0), @("Pendientes", $pen, 4), @("Seguimiento", $seg, 4), @("Respuestas guía", $rg, 4), @("Cómo usarla", $cu, 0), @("Opciones", $op, 4))
$partes = [ordered]@{}
$partes["[Content_Types].xml"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
  (-join (1..6 | ForEach-Object { "<Override PartName=""/xl/worksheets/sheet$_.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" })) +
  '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
  (-join (1..3 | ForEach-Object { "<Override PartName=""/xl/charts/chart$_.xml"" ContentType=""application/vnd.openxmlformats-officedocument.drawingml.chart+xml""/>" })) + '</Types>'
$partes["_rels/.rels"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
$hojasXml = ""; $relsXml = ""
for ($i = 0; $i -lt $orden.Count; $i++) {
  $n = $i + 1; $hojasXml += "<sheet name=""$(Esc $orden[$i][0])"" sheetId=""$n"" r:id=""rId$n""/>"
  $relsXml += "<Relationship Id=""rId$n"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$n.xml""/>"
  $partes["xl/worksheets/sheet$n.xml"] = Xml-Hoja $orden[$i][1] $orden[$i][2] -SinGrilla:($orden[$i][0] -in 'Resumen', 'Cómo usarla')
}
$partes["xl/workbook.xml"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews>' +
  "<sheets>$hojasXml</sheets><definedNames><definedName name=""_xlnm._FilterDatabase"" localSheetId=""2"" hidden=""1"">Seguimiento!`$A`$4:`$N`$$ultima</definedName></definedNames><calcPr calcId=""191029"" fullCalcOnLoad=""1""/></workbook>"
$partes["xl/_rels/workbook.xml.rels"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $relsXml + '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
$partes["xl/styles.xml"] = $estilos
$partes["xl/worksheets/_rels/sheet1.xml.rels"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
$partes["xl/drawings/drawing1.xml"] = $dibujo
$partes["xl/drawings/_rels/drawing1.xml.rels"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + (-join (1..3 | ForEach-Object { "<Relationship Id=""rId$_"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"" Target=""../charts/chart$_.xml""/>" })) + '</Relationships>'
$partes["xl/charts/chart1.xml"] = $g1; $partes["xl/charts/chart2.xml"] = $g2; $partes["xl/charts/chart3.xml"] = $g3

$dir = Split-Path -Parent ([IO.Path]::GetFullPath($Salida))
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
$tmp = "$Salida.tmp"
if (Test-Path $tmp) { Remove-Item $tmp -Force }
$fs = [IO.File]::Open($tmp, 'CreateNew')
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
foreach ($k in $partes.Keys) { $e = $zip.CreateEntry($k); $w = New-Object IO.StreamWriter($e.Open(), $utf8); $w.Write($partes[$k]); $w.Close() }
$zip.Dispose(); $fs.Close()
try { Move-Item $tmp $Salida -Force } catch { Remove-Item $tmp -Force -ErrorAction SilentlyContinue; Write-Output "NO SE PUDO GUARDAR: $Salida esta abierta (en Excel?). Cerrala y volve a intentar."; exit 1 }
$pendN = @($correos | Where-Object { $_.estado -in 'Sin responder', 'Para revisar' }).Count
Write-Output ("LISTO: {0} ({1} correos, {2} pendientes, {3} respuestas guia, {4} buzones, {5} temas)." -f $Salida, $correos.Count, $pendN, $filasGuia.Count, $buzones.Count, $temas.Count)

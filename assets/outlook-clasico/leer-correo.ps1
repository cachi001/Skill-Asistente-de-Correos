# leer-correo.ps1 — Muestra un correo completo (remitente, fecha, asunto, cuerpo) por COM.
# El -Numero es el que aparece en leer-bandeja.ps1 (mismo orden: mas nuevos primero).
#
#   powershell -ExecutionPolicy Bypass -WindowStyle Hidden -File leer-correo.ps1 -Numero 3 [-Buzon Certificaciones] [-Completo]
#
# Por defecto muestra solo el mensaje mas reciente (corta el historial citado del hilo).
# Con -Completo muestra la conversacion entera, con todo lo citado.
param(
  [Parameter(Mandatory=$true)][int]$Numero,
  [string]$Buzon = "",
  [switch]$Completo
)
. "$PSScriptRoot\buzon-comun.ps1"
$ErrorActionPreference = "Stop"
Conectar-Outlook
$store = Elegir-Buzon $Buzon
$inbox = $store.GetDefaultFolder(6)
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
$n = 0; $target = $null
foreach ($m in $items) {
  if ($m.Class -ne 43) { continue }
  $n++
  if ($n -eq $Numero) { $target = $m; break }
}
if (-not $target) { Write-Output "No existe el correo numero $Numero."; exit 1 }
# Resolver el correo del remitente en formato corto (SMTP), no el codigo largo de Exchange
$mail = $target.SenderEmailAddress
try { if ($target.SenderEmailType -eq "EX") { $mail = $target.Sender.GetExchangeUser().PrimarySmtpAddress } } catch {}
Write-Output ("Buzon:  {0} <{1}>" -f $store.DisplayName, (Direccion-DeBuzon $store))
Write-Output ("De:     {0} <{1}>" -f $target.SenderName, $mail)
Write-Output ("Fecha:  {0:dd/MM/yyyy HH:mm}" -f $target.ReceivedTime)
Write-Output ("Asunto: {0}" -f $target.Subject)
Write-Output ("-" * 70)
$cuerpo = $target.Body

# Cortar el historial citado (ahorra tokens): quedarse solo con el mensaje mas reciente.
$marcadores = @(
  '(?m)^_{5,}\s*$',               # linea de guiones bajos de Outlook
  '(?m)^De:\s.+',                 # inicio de un correo citado (es)
  '(?m)^From:\s.+',               # idem (en)
  '(?m)^-{3,}\s*Mensaje original', # "----- Mensaje original -----"
  '(?m)^El\s.+escribi[oó]:\s*$'   # "El ... escribió:"
)
$corte = $cuerpo.Length
foreach ($mk in $marcadores) {
  $m = [regex]::Match($cuerpo, $mk)
  if ($m.Success -and $m.Index -lt $corte -and $m.Index -gt 40) { $corte = $m.Index }
}
$recortadoHistorial = (-not $Completo) -and ($corte -lt $cuerpo.Length)
if ($recortadoHistorial) { $cuerpo = $cuerpo.Substring(0, $corte).TrimEnd() }
$limite = if ($Completo) { 30000 } else { 4000 }
if ($cuerpo.Length -gt $limite) { $cuerpo = $cuerpo.Substring(0,$limite) + "`n...(texto largo recortado)..." }
Write-Output $cuerpo
if ($recortadoHistorial) { Write-Output ("`n[se omitio el historial citado del hilo. Para leer la conversacion entera: leer-correo.ps1 -Numero {0}{1} -Completo]" -f $Numero, $(if ($Buzon) { " -Buzon `"$Buzon`"" } else { "" })) }

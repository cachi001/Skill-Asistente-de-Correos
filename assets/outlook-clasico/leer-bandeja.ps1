# leer-bandeja.ps1 — Lista correos de la bandeja de entrada del Outlook clasico por COM.
# No muestra ventanas. Sin token, sin navegador, sin consentimiento de admin.
#
#   powershell -ExecutionPolicy Bypass -WindowStyle Hidden -File leer-bandeja.ps1 [-Buzon Certificaciones] [-Cantidad 25] [-SoloSinLeer]
#
# Sin -Buzon lee tu cuenta. Los buzones disponibles salen de listar-buzones.ps1.
# El numero de cada correo sirve para leer-correo.ps1 / crear-borrador.ps1 (con el mismo -Buzon).
param(
  [string]$Buzon = "",
  [int]$Cantidad = 25,
  [switch]$SoloSinLeer
)
. "$PSScriptRoot\buzon-comun.ps1"
$ErrorActionPreference = "Stop"
Conectar-Outlook
$store = Elegir-Buzon $Buzon
$inbox = $store.GetDefaultFolder(6)   # 6 = Bandeja de entrada
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
Write-Output ("BUZON: {0} <{1}> | Total: {2} | Sin leer: {3}" -f $store.DisplayName, (Direccion-DeBuzon $store), $items.Count, $inbox.UnReadItemCount)
Write-Output ("=" * 70)
$n = 0          # posicion en la bandeja (la misma que usan leer-correo y crear-borrador)
$mostrados = 0
$sinLeerFaltan = $inbox.UnReadItemCount
foreach ($m in $items) {
  if ($m.Class -ne 43) { continue }         # 43 = MailItem
  $n++
  if ($SoloSinLeer) {
    if ($sinLeerFaltan -le 0) { break }     # ya no quedan sin leer: no recorrer el resto
    if (-not $m.UnRead) { continue }
    $sinLeerFaltan--
  }
  $mostrados++
  if ($mostrados -gt $Cantidad) { break }
  $de = $m.SenderName; if (-not $de) { $de = "(sin remitente)" }
  if ($de.Length -gt 26) { $de = $de.Substring(0,24) + ".." }
  $marca = if ($m.UnRead) { "*" } else { " " }
  Write-Output ("{0,3}. [{1}] {2:dd/MM HH:mm}  {3,-26}  {4}  (clave {5})" -f $n, $marca, $m.ReceivedTime, $de, $m.Subject, (Clave-DeCorreo $m))
}
if ($mostrados -eq 0) { Write-Output $(if ($SoloSinLeer) { "No hay correos sin leer en esta bandeja." } else { "La bandeja de entrada esta vacia." }) }
Write-Output ("=" * 70)
Write-Output "(* = sin leer)  ver uno: leer-correo.ps1 -Numero <n> -Clave <clave> (con el mismo -Buzon)"

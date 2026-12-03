# leer-correo.ps1 - Muestra un correo (remitente, destinatarios, fecha, asunto, adjuntos y texto) por COM.
# No lo marca como leido.
#
#   ... leer-correo.ps1 -Numero 3 -Clave 0A1B2C3D4E5F [-Buzon Certificaciones] [-Completo]
#
# -Numero y -Clave salen de ponerse-al-dia.ps1 o leer-bandeja.ps1. Pasa siempre la -Clave: el
# numero cambia si entra un correo nuevo, la clave no (asi nunca se lee el correo equivocado).
# Por defecto muestra solo el mensaje mas reciente (corta lo citado de mensajes anteriores).
# Con -Completo muestra la conversacion entera, con todo lo citado.
param(
  [Parameter(Mandatory=$true)][int]$Numero,
  [string]$Clave = "",
  [string]$Buzon = "",
  [switch]$Completo
)
. "$PSScriptRoot\buzon-comun.ps1"
$ErrorActionPreference = "Stop"
Conectar-Outlook
$store = Elegir-Buzon $Buzon
$target = Buscar-Correo $store $Numero $Clave

Write-Output ("Buzon:  {0} <{1}>" -f $store.DisplayName, (Direccion-DeBuzon $store))
Write-Output ("De:     {0} <{1}>" -f $target.SenderName, (Correo-DeRemitente $target))
Write-Output ("Para:   {0}" -f $target.To)
if ($target.CC) { Write-Output ("CC:     {0}   (si se responde, preguntar si va a todos: crear-borrador -ResponderATodos)" -f $target.CC) }
Write-Output ("Fecha:  {0:dd/MM/yyyy HH:mm}" -f $target.ReceivedTime)
Write-Output ("Asunto: {0}" -f $target.Subject)
Write-Output ("Clave:  {0}" -f (Clave-DeCorreo $target))
$adj = @(Adjuntos-DeCorreo $target)
if ($adj.Count -gt 0) { Write-Output ("Adjuntos ({0}): {1}" -f $adj.Count, ($adj -join "; ")) }
$resp = Estado-Respuesta $target
if ($resp) { Write-Output ("Estado: ya {0} desde Outlook" -f $resp) }
Write-Output ("-" * 70)

$cuerpo = [string]$target.Body
$recortadoHistorial = $false
if (-not $Completo) {
  $c = Cortar-Historial $cuerpo
  if ($c.citado) { $cuerpo = $c.texto; $recortadoHistorial = $true }
}
$limite = if ($Completo) { 60000 } else { 6000 }
$recortadoLargo = $cuerpo.Length -gt $limite
if ($recortadoLargo) { $cuerpo = $cuerpo.Substring(0, $limite) }
Write-Output $cuerpo.TrimEnd()

$cmd = "leer-correo.ps1 -Numero {0} -Clave {1}{2} -Completo" -f $script:numeroReal, (Clave-DeCorreo $target), $(if ($Buzon) { " -Buzon `"$Buzon`"" } else { "" })
if ($recortadoHistorial) { Write-Output "`n[Se omitio lo citado de mensajes anteriores. Para leer la conversacion entera: $cmd]" }
if ($recortadoLargo -and -not $Completo) { Write-Output "`n[El texto es muy largo y se corto. Para leerlo entero: $cmd]" }
if ($recortadoLargo -and $Completo) { Write-Output "`n[ATENCION: el correo es larguisimo y se mostraron solo los primeros $limite caracteres. Avisale a la persona que lo lea entero en Outlook antes de responder.]" }

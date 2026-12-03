# crear-borrador.ps1 - Crea un borrador (NO lo envia). Queda en Borradores para revisar.
#
# Responder a un correo de la bandeja (mantiene el hilo y el destinatario):
#   ... crear-borrador.ps1 -Numero 3 -Clave 0A1B2C3D4E5F -CuerpoArchivo "C:\...\respuesta.txt" [-Buzon Certificaciones] [-ResponderATodos]
# Correo nuevo a una direccion:
#   ... crear-borrador.ps1 -Para "alguien@frm.utn.edu.ar" -Asunto "..." -CuerpoArchivo "..." [-Buzon ...]
#
# -Clave es obligatoria al responder: sale del listado junto al numero y asegura que se responde
# el correo correcto aunque haya entrado otro y los numeros se hayan corrido.
# -ResponderATodos responde tambien a los que estaban en copia (solo si la persona lo eligio).
# Con -Buzon, el -Numero es el de ese buzon y la respuesta SALE DESDE ese buzon
# (cuenta agregada: se envia con esa cuenta; compartido: "en nombre de" su direccion).
# Para textos largos conviene -CuerpoArchivo (ruta a un .txt en UTF-8) en vez de -Cuerpo.
# Devuelve un CODIGO DE ENVIO de un solo uso: enviar-borrador.ps1 solo envia con ese codigo.
# Si el buzon esta en modo solo lectura (modo-buzon.ps1), no crea nada.
param(
  [int]$Numero = 0,
  [string]$Clave = "",
  [switch]$ResponderATodos,
  [string]$Buzon = "",
  [string]$Para = "",
  [string]$Asunto = "",
  [string]$Cuerpo = "",
  [string]$CuerpoArchivo = "",
  [string]$Adjunto = ""        # una o varias rutas separadas por punto y coma ';'
)
. "$PSScriptRoot\buzon-comun.ps1"
$ErrorActionPreference = "Stop"
if ($CuerpoArchivo) {
  if (-not (Test-Path $CuerpoArchivo)) { Write-Output "ERROR: no existe el archivo del cuerpo: $CuerpoArchivo"; exit 1 }
  $Cuerpo = Get-Content $CuerpoArchivo -Raw -Encoding UTF8
}
if (-not $Cuerpo) { Write-Output "ERROR: falta el cuerpo del mensaje."; exit 1 }
if ($Numero -gt 0 -and -not $Clave) { Write-Output "ERROR: para responder hace falta -Clave (sale del listado junto al numero). Sin ella se podria responder el correo equivocado."; exit 1 }
$Adjuntos = @()
if ($Adjunto) { $Adjuntos = $Adjunto.Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ } }
foreach ($a in $Adjuntos) { if (-not (Test-Path $a)) { Write-Output "ERROR: no existe el adjunto: $a"; exit 1 } }
Conectar-Outlook
$store = Elegir-Buzon $Buzon
Exigir-Escritura $store

$orig = $null
if ($Numero -gt 0 -or $Clave) {
  $orig = Buscar-Correo $store $Numero $Clave
  $mail = if ($ResponderATodos) { $orig.ReplyAll() } else { $orig.Reply() }
  $mail.Body = $Cuerpo + "`r`n`r`n" + $mail.Body   # respuesta arriba, cita abajo
  $tipo = "{0} a {1} ({2:dd/MM HH:mm}: {3})" -f $(if ($ResponderATodos) { "RESPUESTA A TODOS" } else { "RESPUESTA" }), $orig.SenderName, $orig.ReceivedTime, $orig.Subject
} else {
  if (-not $Para -or -not $Asunto) { Write-Output "ERROR: para un correo nuevo hace falta -Para y -Asunto."; exit 1 }
  $mail = $ol.CreateItem(0)   # 0 = MailItem
  $mail.To = $Para
  $mail.Subject = $Asunto
  $mail.Body = $Cuerpo
  $tipo = "NUEVO"
}
Fijar-Remitente $mail $store
foreach ($a in $Adjuntos) { [void]$mail.Attachments.Add($a) }
$mail.Save()
$desde = Remitente-DeBorrador $mail
$cod = Nuevo-CodigoEnvio $mail $desde
Write-Output ("Borrador {0} creado (sin enviar)." -f $tipo)
Write-Output ("Sale desde: {0} | Para: {1} | Asunto: {2}" -f $desde, $mail.To, $mail.Subject)
$nombresAdj = @(foreach ($x in $mail.Attachments) { $x.FileName })
if ($nombresAdj.Count -gt 0) {
  Write-Output ("Adjuntos que lleva ({0}): {1}" -f $nombresAdj.Count, ($nombresAdj -join "; "))
  if ($orig) { Write-Output "   (al responder, Outlook puede dejar imagenes del correo original, como la de una firma: decile a la persona cuales van, por si no quiere mandarlas)" }
}
if ($mail.CC) { Write-Output ("CC: {0}" -f $mail.CC) }
if ($orig -and $orig.CC -and -not $ResponderATodos) { Write-Output ("OJO: el correo original tenia gente en copia ({0}) y esta respuesta NO les llega. Si la persona quiere que les llegue, avisale: se borra este borrador y se arma otro con -ResponderATodos." -f $orig.CC) }
Write-Output ("CODIGO DE ENVIO: {0}  (sirve para enviar SOLO este borrador, una sola vez, con el OK de la persona)" -f $cod)

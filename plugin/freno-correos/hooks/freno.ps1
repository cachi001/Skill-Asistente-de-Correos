# Freno de correos: se ejecuta solo antes de las herramientas de Gmail que envian o borran
# (ver hooks.json), asi no hace mas lento nada mas.
#   -Accion preguntar : Claude Code le pide a la persona que confirme (la IA no puede saltearlo)
#   -Accion bloquear  : no se hace nunca (papelera, spam, borrar etiquetas)
param([ValidateSet("preguntar", "bloquear")][string]$Accion = "preguntar")
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false
$entrada = try { $txt = [Console]::In.ReadToEnd(); if ($txt) { $txt.Trim([char]0xFEFF) | ConvertFrom-Json } } catch { $null }
$herramienta = if ($entrada) { [string]$entrada.tool_name } else { "" }
$que = switch -Regex ($herramienta) {
  'send_message|send_draft' { "ENVIAR un correo"; break }
  'reply' { "RESPONDER un correo (sale enseguida)"; break }
  'forward' { "REENVIAR un correo"; break }
  'trash' { "mandar correos a la PAPELERA"; break }
  'spam' { "marcar correos como SPAM"; break }
  'delete_label' { "BORRAR una etiqueta de Gmail"; break }
  'label' { "CAMBIAR las etiquetas de un correo (puede sacarlo de la bandeja de entrada)"; break }
  default { "hacer un cambio en el correo" }
}
$para = ""
if ($entrada -and $entrada.tool_input) {
  $d = @($entrada.tool_input.to, $entrada.tool_input.recipients, $entrada.tool_input.recipient) | Where-Object { $_ } | Select-Object -First 1
  if ($d) { $para = " Para: " + (@($d) -join ", ") + "." }
}
if ($Accion -eq "bloquear") {
  $decision = "deny"
  $motivo = "Freno de correos: la skill no puede $que. Si de verdad hay que hacerlo, hacelo vos desde Gmail."
} else {
  $decision = "ask"
  $motivo = "Freno de correos: Claude quiere $que.$para Aceptá solo si vos le diste el OK a ese correo."
}
@{ hookSpecificOutput = @{ hookEventName = "PreToolUse"; permissionDecision = $decision; permissionDecisionReason = $motivo } } | ConvertTo-Json -Depth 3 -Compress
exit 0

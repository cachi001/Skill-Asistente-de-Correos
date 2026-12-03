# instalar-outlook.ps1 - Instala el Outlook CLASICO (el que la skill maneja) con la herramienta
# oficial de Microsoft (Office Deployment Tool). Es la misma instalacion que se probo y funciono
# el 25/11/2026 (ver docs/Investigacion-y-Solucion-Correos-TUP.pdf, seccion 5):
#   - Producto Microsoft 365 Apps (O365ProPlusRetail), se activa con la cuenta institucional (A3).
#   - Excluye el Outlook NUEVO (OutlookForWindows): si no, queda el nuevo por defecto.
#   - Si la PC tiene un Office viejo (2016/2019 MSI) lo reemplaza (RemoveMSI) por el actual
#     completo, para no perder Word ni Excel. Sin Office previo, instala SOLO Outlook.
#   - Si ya tiene un Office actual, le suma solo Outlook respetando version, canal, idioma,
#     bits y programas; si su Office no trae Outlook (Hogar y Estudiantes), lo agrega al lado.
#   - Los archivos van a C:\Users\Public (el instalador de Microsoft no lee carpetas privadas).
#   - Baja el paquete directo de Microsoft (sin paquete local: un paquete parcial da error 1603).
#
#   ... instalar-outlook.ps1 -Revisar              que hay, que va a hacer y TODOS los riesgos (no cambia nada)
#   ... instalar-outlook.ps1 -Confirmado           instala. SOLO despues de contarle los riesgos a la
#                                                  persona y de que diga que si (Windows pide permiso: "Si")
#   ... instalar-outlook.ps1 -VolverAlClasico      apaga el interruptor "Nuevo Outlook"
#   ... instalar-outlook.ps1 -SoloPreparar         baja y verifica el instalador, sin instalar
#
# Tarda de 10 a 25 minutos segun internet: la skill lo lanza en segundo plano.
param([switch]$Revisar, [switch]$Confirmado, [switch]$VolverAlClasico, [switch]$SoloPreparar)
. "$PSScriptRoot\buzon-comun.ps1"
$ProgressPreference = "SilentlyContinue"
$e = Estado-Outlook

# Programas de Office viejos instalados con MSI (2010-2019). RemoveMSI los saca TODOS
# (tambien Visio, Project, etc. si los hay), por eso se listan en los riesgos.
$msi = @(Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
                         "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*" -ErrorAction SilentlyContinue |
         Where-Object { $_.DisplayName -match '^Microsoft (Office|Visio|Project|Access|Excel|Word|PowerPoint|Outlook|Publisher|OneNote|InfoPath|SharePoint Designer|Lync|Skype)' -and
                        $_.WindowsInstaller -eq 1 -and $_.SystemComponent -ne 1 } |
         Select-Object -ExpandProperty DisplayName -Unique)
$hayOfficeViejo = $msi.Count -gt 0

# Office actual ("Hacer clic y ejecutar": Microsoft 365, 2019, 2021, 2024). Se RESPETA tal cual:
# misma version y canal, mismos idiomas, mismos 32/64 bits y mismos programas; solo se suma Outlook.
# (Probado en GitHub Actions el 02/12/2026: ver .github/workflows/probar-instalacion.yml.)
$c2r = try { Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop } catch { $null }
$productos = @(if ($c2r -and $c2r.ProductReleaseIds) { ([string]$c2r.ProductReleaseIds) -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } })
# Productos que traen Outlook (Microsoft 365 Apps/Empresa/Personal/Familia, Professional, Standard,
# Hogar y Empresas...). Los que no (Hogar y Estudiantes, Word u otro suelto) no lo pueden sumar.
$conOutlook = $productos | Where-Object { $_ -match '^(O365(ProPlus|Business|HomePrem|SmallBusPrem|EduCloud)|ProPlus|Standard|HomeBusiness|Professional|Mondo)' } | Select-Object -First 1
$canales = @{
  '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current';          '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'MonthlyEnterprise'
  '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'SemiAnnual';       'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'SemiAnnualPreview'
  '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'CurrentPreview';   '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'BetaChannel'
  'f2e724c1-748f-4b47-8fb8-8e0d210e9208' = 'PerpetualVL2019';  '5030841d-c919-4594-8d2d-84ae4f96e58e' = 'PerpetualVL2021'
  '7983bac0-e531-40cf-be00-fd24fe66619c' = 'PerpetualVL2024'
}
$canal = $null
if ($c2r) {
  foreach ($u in @($c2r.UpdateChannel, $c2r.CDNBaseUrl)) {
    if ($u -and ([string]$u).ToLower() -match '[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}' -and $canales[$Matches[0]]) { $canal = $canales[$Matches[0]]; break }
  }
}
$appsOffice = 'Access','Bing','Excel','Groove','Lync','OneDrive','OneNote','Outlook','OutlookForWindows','PowerPoint','Publisher','Teams','Word'
$soloOutlook = $appsOffice | Where-Object { $_ -ne 'Outlook' }   # excluir todo menos el Outlook clasico

$modo = if ($hayOfficeViejo) { "reemplazar" } elseif ($conOutlook) { "sumar" } elseif ($productos.Count) { "al lado" } else { "solo outlook" }

function Riesgos {
  $r = @()
  if ($hayOfficeViejo) {
    $r += "Se DESINSTALA el Office que tiene ahora: " + ($msi -join ", ") + ". Se reemplaza por el Office actual (Outlook clasico, Word, Excel, PowerPoint, Access, Publisher, OneNote). Si alguno de la lista no esta en el Office actual (por ejemplo Visio o Project), se pierde."
    $r += "El Office nuevo se activa con la cuenta institucional, no con la clave del Office viejo. Si deja de tener esa cuenta (por ejemplo, deja de trabajar o estudiar ahi), se queda sin Office."
    $r += "Si la cuenta no incluye Office de escritorio (las A1 no; las A3 y A5 si), el Office viejo se saca igual y el nuevo no se puede activar: se quedaria sin Office que funcione. Confirmar la licencia antes."
    $r += "Los correos, la cuenta de Outlook y los documentos NO se borran (en la prueba del 25/11 quedaron todos)."
  } elseif ($modo -eq "sumar") {
    $r += "Se le suma Outlook clasico al Office que ya tiene ($conOutlook). Queda igual todo lo demas: los mismos programas, la misma version, el mismo idioma. No se agregan otros programas."
    $r += "Usa la licencia de ese Office: si ya lo usa activado, Outlook queda activado igual."
  } elseif ($modo -eq "al lado") {
    $r += "Su Office (" + ($productos -join ", ") + ") no trae Outlook. Se agrega solo el Outlook clasico de Microsoft 365, al lado; su Office queda igual."
    $r += "Ese Outlook se activa con la cuenta institucional: si la cuenta no incluye Office de escritorio (las A1 no; las A3 y A5 si), queda instalado pero sin poder usarse. Su otro Office sigue andando igual."
  } else {
    $r += "Se instala solo el Outlook clasico. No se toca ningun otro programa."
    $r += "Se activa con la cuenta institucional: si la cuenta no incluye Office de escritorio (las A1 no; las A3 y A5 si), Outlook queda instalado pero sin poder usarse."
  }
  if ($e.nuevo) { $r += "El Outlook nuevo queda instalado al lado; no se usa ni molesta." }
  $abiertos = @(Get-Process WINWORD, EXCEL, POWERPNT, OUTLOOK, MSACCESS, MSPUB, ONENOTE, VISIO, WINPROJ -ErrorAction SilentlyContinue | Select-Object -ExpandProperty ProcessName -Unique)
  $r += "Durante la instalacion Microsoft CIERRA solos Word, Excel, Outlook y el resto de Office, sin preguntar: lo que no este guardado se pierde. Guardar y cerrar todo antes." + $(if ($abiertos) { " AHORA estan abiertos: " + ($abiertos -join ", ") + "." } else { "" })
  $r += "Tarda de 10 a 25 minutos y baja entre 2 y 3 GB de internet. No apagar ni reiniciar la PC mientras tanto."
  $libre = try { [math]::Round((Get-PSDrive C -ErrorAction Stop).Free / 1GB, 1) } catch { $null }
  if ($null -ne $libre -and $libre -lt 10) { $r += "Hay poco espacio en el disco C: ($libre GB libres; hacen falta unos 10 GB)." }
  $esAdminPosible = [bool]((whoami /groups) -match 'S-1-5-32-544')
  $r += "Windows va a pedir permiso de administrador (el cartel 'Desea permitir que esta aplicacion haga cambios'). " + $(if ($esAdminPosible) { "Esta cuenta puede darlo tocando 'Si'." } else { "Esta cuenta NO es administradora: va a hacer falta que alguien con la contrasena de administrador la escriba." })
  $r
}

function Situacion {
  if ($e.clasico -and $e.usaNuevo) { return "USA EL NUEVO" }
  if ($e.clasico) { return "CLASICO" }
  if ($e.office -or $hayOfficeViejo) { return "OFFICE SIN OUTLOOK" }
  if ($e.nuevo) { return "SOLO EL NUEVO" }
  return "NINGUNO"
}
$sit = Situacion

if ($Revisar) {
  switch ($sit) {
    "CLASICO"            { Write-Output ("CLASICO: el Outlook clasico esta instalado ({0}). {1}" -f $e.clasico, $(if ($e.perfil) { "Ya tiene cuenta configurada." } else { "Falta agregar la cuenta: agregar-cuenta.ps1" })) }
    "USA EL NUEVO"       { Write-Output "USA EL NUEVO: el clasico esta instalado pero el interruptor 'Nuevo Outlook' esta prendido, asi que abre el nuevo. Solucion: instalar-outlook.ps1 -VolverAlClasico" }
    "OFFICE SIN OUTLOOK" { Write-Output ("OFFICE SIN OUTLOOK: hay Office pero sin Outlook clasico. Solucion: instalar-outlook.ps1 (" + $(if ($modo -eq "reemplazar") { "reemplaza el Office viejo por el actual; Word y Excel quedan" } else { "le suma Outlook; lo demas queda igual" }) + ").") }
    "SOLO EL NUEVO"      { Write-Output "SOLO EL NUEVO: solo esta el Outlook nuevo, que la skill no puede manejar. Solucion: instalar-outlook.ps1 (instala el clasico)." }
    "NINGUNO"            { Write-Output "NINGUNO: no hay Outlook. Solucion: instalar-outlook.ps1 (instala solo el Outlook clasico)." }
  }
  if ($sit -ne "CLASICO" -and $sit -ne "USA EL NUEVO") {
    foreach ($x in Riesgos) { Write-Output ("RIESGO: " + $x) }
    Write-Output "Para instalar: contarle TODOS los riesgos a la persona, pedirle permiso, y recien con su si: instalar-outlook.ps1 -Confirmado"
  }
  exit 0
}

if ($VolverAlClasico) {
  if (-not $e.clasico) { Write-Output "NO: no hay Outlook clasico instalado. Primero hay que instalarlo (instalar-outlook.ps1)."; exit 1 }
  # CreateSubKey crea las carpetas que falten (Outlook recien instalado y nunca abierto no
  # tiene ni 16.0\Outlook) y abre la que exista sin borrar nada (New-Item -Force si borraria).
  $k = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey('Software\Microsoft\Office\16.0\Outlook\Preferences')
  $k.SetValue('UseNewOutlook', 0, [Microsoft.Win32.RegistryValueKind]::DWord); $k.Close()
  Write-Output "LISTO: el interruptor 'Nuevo Outlook' quedo apagado. Si el Outlook nuevo esta abierto, cerralo; la proxima vez abre el clasico."
  exit 0
}

if ($sit -eq "CLASICO" -or $sit -eq "USA EL NUEVO") { Write-Output ("YA ESTA: el Outlook clasico ya esta instalado ({0}). No hace falta instalar nada." -f $e.clasico); exit 0 }
if (-not $Confirmado -and -not $SoloPreparar) {
  Write-Output "NO INSTALO: falta el permiso de la persona. Primero instalar-outlook.ps1 -Revisar, contarle todos los riesgos, preguntarle, y solo con su si: instalar-outlook.ps1 -Confirmado"
  exit 2
}

# 1. Bajar el instalador oficial (con barra) y comprobar que es de Microsoft
$dir = "C:\Users\Public\correos-tup\instalador"
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
Get-ChildItem $dir -Directory -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue   # nada de paquetes viejos al lado
$setup = Join-Path $dir "setup.exe"
$url = "https://officecdn.microsoft.com/pr/wsus/setup.exe"
Progreso-Iniciar "Instalando Outlook"
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$wc = New-Object Net.WebClient
try {
  $tarea = $wc.DownloadFileTaskAsync($url, $setup)
  while (-not $tarea.IsCompleted) {
    $van = 0; if (Test-Path $setup) { $van = (Get-Item $setup).Length }
    Progreso-Avanzar ([math]::Min(99, [int](100 * $van / 7000000))) 100 "Bajando el instalador de Microsoft"
    Start-Sleep -Milliseconds 200
  }
  if ($tarea.IsFaulted) { throw $tarea.Exception }
} catch {
  Progreso-Cerrar
  Write-Output "NO SE PUDO BAJAR el instalador de Microsoft. Revisa que haya internet y volve a intentar."
  exit 1
}
Progreso-Cerrar
$firma = Get-AuthenticodeSignature $setup
if ($firma.Status -ne "Valid" -or $firma.SignerCertificate.Subject -notmatch "Microsoft Corporation") {
  Remove-Item $setup -Force -ErrorAction SilentlyContinue
  Write-Output "NO INSTALO: el instalador bajado no tiene la firma de Microsoft. Lo borre por seguridad."
  exit 1
}

# 2. Configuracion segun lo que ya hay (ver $modo arriba)
#   solo outlook : Microsoft 365 Apps con todo excluido menos Outlook.
#   reemplazar   : Office viejo MSI -> Microsoft 365 Apps completo (RemoveMSI), sin el Outlook nuevo.
#   sumar        : el MISMO producto que ya tiene, con sus mismas exclusiones menos Outlook.
#   al lado      : su Office no trae Outlook -> se agrega Microsoft 365 Apps solo con Outlook.
# Con Office ya instalado se repiten su version (MatchInstalled), canal, idiomas y bits:
# Office no deja mezclar 32 y 64 bits ni dos versiones distintas.
if ($c2r) {
  $bits = if ($c2r.Platform -eq 'x86') { "32" } else { "64" }
  $atrAdd = "OfficeClientEdition=""$bits"" Version=""MatchInstalled""" + $(if ($canal) { " Channel=""$canal""" } else { "" })
  # MatchInstalled solo sirve para un producto que YA esta (sumar). Para uno nuevo (al lado,
  # reemplazar) Microsoft lo ignora sin error ("has no full-product culture to add, ignoring
  # the add": probado en GitHub Actions con Hogar y Estudiantes), asi que va el idioma que ya tiene.
  $culturas = @(([string]$c2r.ClientCulture) -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^[a-z]{2}-[a-z]{2}$' })
  $idioma = if ($modo -eq "sumar") { "MatchInstalled" } elseif ($culturas) { $culturas[0] } else { "es-es" }
} else {
  $bits = if ([Environment]::Is64BitOperatingSystem) { "64" } else { "32" }
  $atrAdd = "OfficeClientEdition=""$bits"" Channel=""Current"""
  $idioma = "es-es"
}
switch ($modo) {
  "sumar" {
    $producto = $conOutlook
    $antes = [string]$c2r.("$conOutlook.ExcludedApps")
    $fuera = @($antes -split ',' | ForEach-Object { $x = $_.Trim(); $appsOffice | Where-Object { $_ -eq $x } } | Where-Object { $_ -ne 'Outlook' })
    $fuera = @($fuera + 'OutlookForWindows' | Select-Object -Unique)
  }
  "reemplazar" { $producto = "O365ProPlusRetail"; $fuera = @("OutlookForWindows", "Groove", "Lync") }
  default      { $producto = "O365ProPlusRetail"; $fuera = $soloOutlook }   # solo outlook / al lado
}
$logs = Join-Path $dir "logs"
$xml = @"
<Configuration>
  <Add $atrAdd>
    <Product ID="$producto">
      <Language ID="$idioma" />
$(($fuera | ForEach-Object { "      <ExcludeApp ID=""$_"" />" }) -join "`r`n")
    </Product>
  </Add>
$(if ($modo -eq "reemplazar") { "  <RemoveMSI />`r`n" })  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
  <Property Name="SharedComputerLicensing" Value="0" />
  <Display Level="Full" AcceptEULA="TRUE" />
  <Logging Level="Standard" Path="$logs" />
</Configuration>
"@
$cfg = Join-Path $dir "configuracion.xml"
[IO.File]::WriteAllText($cfg, $xml)
$que = switch ($modo) {
  "reemplazar" { "reemplaza el Office viejo por el actual (Outlook clasico, Word, Excel y PowerPoint)" }
  "sumar"      { "suma Outlook clasico al Office que ya hay ($conOutlook), sin cambiar nada mas" }
  "al lado"    { "agrega solo el Outlook clasico al lado de su Office ($($productos -join ', '))" }
  default      { "instala solo el Outlook clasico" }
}

if ($SoloPreparar) {
  Write-Output ("PREPARADO: instalador de Microsoft verificado ({0}). Va a: {1}. Configuracion en {2}. No se instalo nada." -f $firma.SignerCertificate.Subject.Split(',')[0], $que, $cfg)
  exit 0
}

# 3. Instalar: Windows pide permiso ("Si") y aparece la ventana de Microsoft con su barra
try {
  $p = Start-Process -FilePath $setup -ArgumentList "/configure `"$cfg`"" -WorkingDirectory $dir -Verb RunAs -PassThru
} catch {
  Write-Output "CANCELADO: no se acepto el permiso de Windows. Cuando quieras lo volvemos a intentar y en el cartel tocas 'Si'."
  exit 1
}
$p.WaitForExit()   # con /configure, setup.exe espera a que la instalacion termine
# Por las dudas, darle unos minutos a que aparezca OUTLOOK.EXE
for ($i = 0; $i -lt 20 -and -not (Estado-Outlook).clasico; $i++) { Start-Sleep -Seconds 15 }
$e = Estado-Outlook
if ($e.clasico) {
  Write-Output ("INSTALADO: el Outlook clasico quedo en {0} ({1}). Siguiente paso: agregar-cuenta.ps1 (la primera vez Outlook pide iniciar sesion, y eso activa la licencia)." -f $e.clasico, $que)
  exit 0
}
$cod = try { $p.ExitCode } catch { "?" }
Write-Output ("NO SE INSTALO (codigo {0}). Detalle de Microsoft en los .log mas nuevos de {1} y de C:\Windows\Temp (se llaman como la PC + la fecha). Si la cuenta no incluye Office de escritorio (por ejemplo las A1), Microsoft no deja usarlo con esa cuenta." -f $cod, $env:TEMP)
exit 1

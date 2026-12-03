<div align="center">

<img src=".github/readme/portada.jpg" alt="Asistente de Correos - Tecnicatura Universitaria en Programación, UTN. Una skill para Claude que te ayuda con tu buzón." width="100%">

### Tu buzón al día, sin que salga nada que no aprobaste.

Una skill para **Claude Code** que lee los correos de un buzón institucional o de Gmail de la
**Tecnicatura Universitaria en Programación (TUP, UTN)**, los clasifica, busca cómo ya se respondió
y deja cada respuesta lista para que la revises y la envíes. También atiende buzones compartidos.

![version](https://img.shields.io/badge/versión-0.7.1-1f5fa8)
![licencia](https://img.shields.io/badge/licencia-Apache--2.0-1a7f45)
![plataforma](https://img.shields.io/badge/Claude%20Code-terminal%20y%20escritorio-6b7684)
![correo](https://img.shields.io/badge/correo-Gmail%20%7C%20Microsoft%20365-c2410c)
![planilla](https://img.shields.io/badge/planilla-Google%20Sheets%20%7C%20Excel-188038)

[**Instalación**](#instalación) · [**Cómo trabaja**](#cómo-trabaja) · [**Qué hace**](#qué-hace) · [**Uso**](#uso) · [**Decisiones de diseño**](#decisiones-de-diseño)

</div>

---

<div align="center">
<img src=".github/readme/como-se-usa.gif" alt="Animación: llega un correo, la skill busca cómo se respondió antes, arma la respuesta con su fuente y pide el OK antes de enviar." width="720">
</div>

> **La IA lee, clasifica y redacta. Lo que dice la respuesta lo decide una base de conocimiento
> que valida la persona, separada por facultad y modalidad. Lo que sale del buzón lo decide la
> persona, correo por correo.**

Pensada para gente **sin conocimiento técnico**: habla en castellano simple, explica antes de hacer
y va de a un paso. No instala servidores ni pide contraseñas.

---

## Cómo trabaja

```mermaid
flowchart LR
    A["Llega un correo"] --> B["Lo clasifica<br/>tema, facultad, modalidad"]
    B --> C["Busca cómo se respondió<br/>en tus enviados y en la base"]
    C --> D["Arma la respuesta<br/>con su fuente"]
    D --> E{"¿Tu OK?"}
    E -- "Enviar" --> F["Sale el correo"]
    E -- "Borrador" --> G["Queda para después"]
    E -- "Cambiar" --> D
    F --> H[("Planilla de<br/>seguimiento")]
    G --> H
```

<table>
  <tr>
    <td width="50%" valign="top">
      <img src=".github/readme/busca.jpg" alt="La skill encuentra en los enviados cómo se respondió antes y el tema en la base de respuestas.">
      <br><b>1. Busca cómo se respondió antes.</b> Recorre tus enviados una sola vez y después
      encuentra al instante cómo se contestó algo parecido, y en qué tema de la base está.
    </td>
    <td width="50%" valign="top">
      <img src=".github/readme/respuesta.jpg" alt="Respuesta propuesta con su fuente y un hueco COMPLETAR donde falta un dato.">
      <br><b>2. Arma la respuesta con tu estilo.</b> Cada borrador muestra de dónde sale. Si falta
      un dato, deja un hueco <code>[COMPLETAR]</code> y te pregunta: nunca lo inventa.
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src=".github/readme/ok.jpg" alt="Diálogo: Enviar este correo, Dejarlo como borrador o Cambiar algo antes.">
      <br><b>3. Nada sale sin tu OK.</b> Enviar, dejar como borrador o cambiar algo. Cada OK vale
      por un solo correo y no se puede usar dos veces.
    </td>
    <td width="50%" valign="top">
      <img src=".github/readme/planilla.jpg" alt="Planilla de seguimiento con resumen y gráfico de correos por estado.">
      <br><b>4. Todo queda en tu planilla.</b> Resumen con gráficos, lo pendiente con los días que
      lleva esperando, el estado de cada correo y las respuestas guía.
    </td>
  </tr>
</table>

## Qué hace

| Función | Qué hace |
|---|---|
| **Lee la bandeja** | Lista todo lo que está sin responder, en una pasada. |
| **Clasifica razonando** | Por tema (según para qué usás el buzón), **facultad** y **modalidad**. No por palabras fijas. |
| **Redacta borradores** | Desde la base validada, **adaptando el tono**: formal o informal según el correo. |
| **Envía solo con tu OK** | Uno por uno, con adjuntos si hacen falta. Cada borrador tiene un **código de envío de un solo uso**: sin él no sale, y no se puede mandar dos veces. |
| **Modo solo lectura** | Por buzón. Si un correo es solo para mirar, la skill no puede armar ni enviar nada desde ahí, aunque alguien lo pida por error. |
| **Aprende de lo enviado** | Indexa tus enviados una vez y desde ahí responde con lo que ya se contestó. |
| **Muestra qué hace** | Pasos numerados en el chat y una ventanita con barra y tiempo restante para lo que tarda. |
| **Lleva la planilla** | Siempre con el mismo formato. En **Google Sheets** si tenés los conectores, o en **Excel** en tu PC. Si pedís otra hoja u otro gráfico, lo arma con el mismo estilo. |
| **Hace informes** | Del estado del correo: rápido en el chat o en PDF. |
| **Nunca inventa** | Ni datos, ni facultades mezcladas. |

## Cómo se conecta al correo

| Camino | Cómo conecta | Cuándo se usa |
|---|---|---|
| **Gmail** | Conector oficial de Claude (un login de Google) | El buzón es Gmail |
| **Microsoft 365 (Outlook clásico)** | El Outlook de escritorio ya instalado, por su interfaz COM | El buzón es Microsoft 365, incluidos los compartidos |

<table>
  <tr>
    <td width="55%" valign="top">
      El <b>modo Outlook clásico</b> no usa token, no abre el navegador y no necesita ningún
      permiso del administrador: la skill le da órdenes al Outlook que ya está abierto y con tu
      sesión iniciada, como lo haría una macro. Quien habla con Microsoft es Outlook (la app
      oficial), con tu login y tu MFA.
      <br><br>
      Si no tenés el Outlook clásico, la skill revisa tu equipo sin cambiar nada, te explica qué
      va a hacer y <b>lo instala con la herramienta oficial de Microsoft, solo si le das
      permiso</b>. Respeta el Office que ya tenés: versión, idioma y programas.
    </td>
    <td width="45%" valign="top">
      <img src=".github/readme/outlook.jpg" alt="La skill pregunta: ¿Instalo el Outlook clásico ahora? Instalar ahora, Más tarde o Tengo una duda.">
    </td>
  </tr>
</table>

```mermaid
flowchart LR
    M["Microsoft 365"] <-- "login + MFA<br/>(app oficial)" --> O["Outlook en tu PC"]
    O <-- "COM: listá, redactá, enviá" --> S["La skill"]
```

## La base de conocimiento

Es lo único de lo que la skill saca información institucional, y **la valida la persona**. Vive en
archivos Markdown locales, **uno por tema**, en `~/.correos-tup/conocimiento/`, editables a mano.

Los temas dependen de para qué se usa el buzón:

| Buzón de... | Temas de ejemplo |
|---|---|
| Consultas de alumnos | `inscripcion-y-admision` · `cursada` · `examenes` · `tramites-administrativos` |
| Pedidos entre oficinas | `ajustes-razonables` · `altas-de-usuarios` · `resoluciones-y-feriados` |

Cada entrada lleva su **Ámbito** (facultad), **Modalidad** y **Tono sugerido**. **Nunca** guarda datos
personales ni contraseñas. Crece solo con preguntas nuevas y distintas, así que se mantiene chica y
navegable. Lo que no está validado sale con un hueco `[COMPLETAR]`, nunca con un dato inventado.

## Antes de empezar

Necesitás:

- **Claude Code** (terminal o Claude Desktop), **Codex** u **OpenCode**, con tu sesión iniciada.
  Gmail y la planilla en Google Sheets funcionan desde Claude Code; el Outlook institucional y la
  planilla en Excel, desde los tres.
- **Node.js**, para el comando de instalación (`npx`).
- Según tu correo:
  - **Gmail**: el conector de Gmail activado (ver abajo cómo).
  - **Microsoft 365**: una PC con Windows y una cuenta que incluya Office de escritorio
    (**A3 o A5**; la A1 no). Si no tenés el **Outlook clásico** (o solo tenés el nuevo), la skill
    lo instala por vos; vos solo tocás "Sí" en el cartel de Windows.
- **Los conectores de Google Drive y Google Sheets** (opcionales, recomendados), para tener la
  planilla en Google Sheets. Sin ellos, la planilla queda como Excel en tu computadora.

<table>
  <tr>
    <td width="50%" valign="top">
      <b>Qué conector hace falta para qué</b>
      <br><br>
      <b>Gmail</b>: leer el correo y dejar los borradores. Solo si tu buzón es Gmail.
      <br><br>
      <b>Google Drive</b>: <i>crear</i> la planilla en tu Drive.
      <br><br>
      <b>Google Sheets</b>: <i>escribir</i> la planilla: correos, estados, pendientes y respuestas guía.
      <br><br>
      Para la planilla van <b>los dos</b>: Drive crea archivos pero no cambia lo de adentro, y
      Sheets escribe las celdas pero no crea archivos. Si falta alguno, la planilla queda en Excel.
    </td>
    <td width="50%" valign="top">
      <img src=".github/readme/conectores.jpg" alt="Configuración de Claude, sección Conectores, con Gmail, Google Drive y Google Sheets conectados.">
    </td>
  </tr>
</table>

**Cómo activar un conector (una sola vez):** en Claude Desktop tocá tu nombre (abajo a la izquierda)
→ **Configuración** → **Conectores**, buscá el que necesitás y tocá **Conectar**; elegí tu cuenta de
Google y aceptá. Desde el navegador es lo mismo en claude.ai/settings/connectors. Vale para la
terminal y la app, con la misma cuenta de Claude. Si te falta alguno, la skill te avisa y te guía.

## Instalación

### La forma más fácil: pedíselo a Claude

Abrí Claude Code y pegale esta frase:

> Instalá la skill de correos con `npx skills add https://github.com/cachi001/Skill-Asistente-de-Correos -g -a claude-code -y`. Si me falta Node.js, instalalo vos primero. Después revisá con `revisar-equipo` si mi Outlook está listo.

Claude hace todo y te va contando qué hace. Si te pide permiso para correr algo, aceptá.

### Si preferís hacerlo vos

```bash
npx skills add https://github.com/cachi001/Skill-Asistente-de-Correos -g -a claude-code -y
```

Reiniciá Claude Code y listo. Para comprobar que quedó instalada, escribí `/` y buscá
**tup-asistente-correos**, o pedile directamente «ponete al día con los correos».

**En Codex u OpenCode** es el mismo comando, cambiando el final:

```bash
npx skills add https://github.com/cachi001/Skill-Asistente-de-Correos -g -a codex opencode -y
```

- **OpenCode:** la primera vez te pregunta si lo dejás usar la carpeta de la skill: aceptá.
- **Codex:** para manejar Outlook necesita el modo de acceso completo (en su modo normal bloquea
  los programas). La skill te lo explica y te pide permiso antes.

### Freno de correos (opcional, recomendado con Gmail)

<table>
  <tr>
    <td width="55%" valign="top">
      Un complemento que hace que Claude Code te pida confirmación antes de <b>enviar, responder o
      reenviar</b> por Gmail, y que <b>bloquea</b> mandar correos a la papelera o a spam. Lo
      controla el programa, no la IA: aunque la IA se equivoque, el freno no la deja.
      <br><br>
      La skill te lo ofrece; si preferís instalarlo vos:
    </td>
    <td width="45%" valign="top">
      <img src=".github/readme/freno.jpg" alt="Cartel del freno de correos: Claude quiere ENVIAR un correo. No enviar o Confirmar.">
    </td>
  </tr>
</table>

```bash
claude plugin marketplace add cachi001/Skill-Asistente-de-Correos
claude plugin install freno-correos@correos-tup --scope user
```

### Actualizar

```bash
npx skills update tup-asistente-correos -g -y
# y el freno de correos, si lo instalaste:
claude plugin marketplace update correos-tup
claude plugin update freno-correos@correos-tup
```

La primera vez que la uses, la skill revisa qué correos tenés conectados, te pregunta para qué usás
el buzón y crea sola la carpeta de la base de respuestas en `~/.correos-tup/conocimiento/`. No te
pide contraseñas: si hay que iniciar sesión, la escribís vos en la ventana de Google o de Microsoft.

## Uso

Le hablás en castellano, como a una persona:

| Decís | La skill |
|---|---|
| «Ponete al día con los correos de la tecnicatura» | Lee lo sin responder, lo clasifica y te propone cada respuesta |
| «¿Qué tengo sin responder en el mail?» | Te muestra la lista con prioridad y días de espera |
| «Armemos las respuestas tipo con lo que ya contesté» | Arma la base de conocimiento desde tus enviados, para que la valides |
| «Este buzón es solo para mirar, no mandes nada desde acá» | Lo pasa a solo lectura: desde ahí no sale nada |
| «Haceme un informe de cómo viene el correo» | Resumen en el chat o en PDF |

La skill muestra un menú corto, arma la tabla de clasificación y te propone cada respuesta con su
fuente. **Nada sale sin tu OK.**

## Estructura

<details>
<summary>Ver los archivos de la skill</summary>

```
tup-asistente-correos/
├── SKILL.md                      # instrucciones de la skill
├── README.md
├── VERSION
├── references/
│   ├── conectar-buzon.md         # qué camino usar y cómo conectar Gmail
│   ├── outlook-clasico.md        # modo Outlook clásico (COM): requisitos y uso
│   ├── base-de-conocimiento.md   # armado, Ámbito, modalidad, mantenimiento
│   ├── planilla.md               # la planilla: formato, estilo, Google Sheets o Excel
│   └── redaccion.md              # forma y tono (incluye tono adaptativo)
├── assets/
│   ├── plantilla-entrada.md      # formato de cada entrada de la base
│   ├── planilla/
│   │   └── planilla.ps1            # arma la planilla, siempre con el mismo formato
│   └── outlook-clasico/          # scripts COM (ocultos)
│       ├── revisar-equipo.ps1      # chequeo al empezar
│       ├── instalar-outlook.ps1    # instala el Outlook clásico si falta
│       ├── agregar-cuenta.ps1      # abre la ventana para sumar una cuenta
│       ├── esperar-buzon.ps1       # barra mientras baja una cuenta nueva
│       ├── listar-buzones.ps1
│       ├── modo-buzon.ps1          # solo lectura por buzón
│       ├── ponerse-al-dia.ps1      # todo lo sin responder, en una pasada
│       ├── indexar-enviados.ps1    # aprende de los enviados (una vez)
│       ├── buscar-respuestas.ps1   # cómo se respondió antes, al instante
│       ├── buzon-comun.ps1
│       ├── leer-bandeja.ps1
│       ├── leer-correo.ps1
│       ├── crear-borrador.ps1
│       └── enviar-borrador.ps1
├── .claude-plugin/marketplace.json   # para instalar el freno de correos
├── .github/readme/                   # imágenes de este README
└── plugin/freno-correos/             # el freno: confirma envíos y bloquea papelera/spam
```

</details>

## Decisiones de diseño

| Decisión | Por qué |
|---|---|
| **Solo instrucciones, sin servidor propio** | Usa el conector oficial de Gmail y, para Microsoft, el Outlook ya instalado. Menos cosas que instalar y que puedan romperse. |
| **Base en Markdown local, no en una base de datos** | Es criterio humano: la persona la lee, la valida y la corrige en segundos. |
| **Ámbito por entrada** | Un trámite cambia entre facultades; marcar la facultad evita darle a alguien el procedimiento de otra sede. |
| **Borrador primero, envío después** | Crear un borrador no tiene consecuencias; enviar sí. Un OK vale por un solo correo. |
| **La planilla la arma un script, no se copia de otra** | Sale siempre igual para todos, sin depender de ningún archivo compartido, y con los datos de cada persona. |

## Licencia

[Apache-2.0](LICENSE)

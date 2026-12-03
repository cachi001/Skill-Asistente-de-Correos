# Planilla de seguimiento

Leé esto cuando la persona quiera llevar la planilla, pida un informe o pida algo nuevo en la
planilla (otra hoja, otro gráfico). Lleva nombres y correos: es **privada de la persona**, no
se comparte ni se mueve sin que lo pida, y va separada de la base de respuestas.

La planilla sale **siempre con el mismo formato** (el estándar de abajo) y con los datos de
cada persona: sus buzones, sus temas, sus correos y sus respuestas guía. La arma el script
`assets/planilla/planilla.ps1`; nunca se copia de otra planilla. El estándar es la base, no
un límite: si la persona pide otra hoja, otro gráfico u otro cálculo, se hace, siguiendo la
guía de estilo.

## Dónde vive: Google Sheets (recomendado) o Excel en la PC

| | Google Sheets | Excel en la PC |
|---|---|---|
| Cuándo | Hay conector de Google Sheets y de Google Drive | No hay conector (Codex, OpenCode, o no lo activó) |
| Dónde queda | Su Google Drive ("Mi unidad") | `Documentos\Correos TUP\<título>.xlsx` |
| Pendientes | Se arma sola con fórmulas | La reescribe la skill cada vez que actualiza |
| Se ve desde | Cualquier lado, también el celular | Esa PC (con Excel, o Excel en la web subiéndola a OneDrive) |

**Si no hay conector, recomendá activarlo** (una sola vez, con su cuenta de Google) y explicá
cómo, con la pregunta interactiva ("Activarlo ahora (Recomendado)" · "Seguir con Excel en la
PC"). Pasos, en el chat, numerados y cortos:

> **Para tener la planilla en Google Sheets (una sola vez):**
> 1. En Claude Desktop tocá tu nombre (abajo a la izquierda) → **Configuración** →
>    **Conectores**. Desde el navegador es lo mismo en claude.ai/settings/connectors.
> 2. Buscá **Google Drive** y tocá **Conectar**. Elegí tu cuenta de Google y aceptá.
> 3. Hacé lo mismo con **Google Sheets**.
> 4. Volvé acá y escribime "listo".

Si elige Excel, seguí igual: la planilla queda en la PC y cuando active el conector se pasa
a Google sin perder nada (leés el Excel con `-Leer` y lo cargás en la de Google).

`~/.correos-tup/planilla.json` guarda dónde está:
`{ "tipo": "google" | "excel", "titulo", "id", "link" (Google) o "ruta" (Excel), "cuenta", "creada" }`.
Si dice Excel y ahora hay conector, ofrecé pasarla a Google.

**Dá siempre el link o la ruta completa, en su propia línea**, cada vez que la creás, la
actualizás o la persona pregunta por ella, y ofrecé abrírsela (pregunta interactiva; si dice
que sí: `Start-Process "<link o ruta>"`):

    📊 Planilla de seguimiento:
    https://docs.google.com/spreadsheets/d/<id>/edit

## El formato estándar: 6 hojas, en este orden

| Hoja | Qué tiene | Quién la escribe |
|---|---|---|
| **Resumen** | Selector de buzón (Todos o uno), indicadores con su explicación, tablas por estado, tema y prioridad, y tres gráficos | Sola, con fórmulas |
| **Pendientes** | Lo que está "Sin responder" o "Para revisar", lo más nuevo arriba, con "Días esperando" | Sola (Google) o la skill (Excel) |
| **Seguimiento** | Un correo por fila, lo más nuevo arriba | La skill agrega y actualiza; la persona puede corregir |
| **Respuestas guía** | Cada pregunta de la base con su respuesta tipo, ámbito, a quién derivar, vigencia y validación | La skill, desde `~/.correos-tup/conocimiento/` |
| **Cómo usarla** | Para qué sirve cada hoja y qué significa cada opción | Fija |
| **Opciones** | Los valores de las listas (buzones, modalidad, temas, prioridad, revisión, estado) | La persona, para sumar un tema o un buzón |

Columnas de Seguimiento: Fecha · Buzón · Nombre · Correo · Facultad · Modalidad · Tema ·
Qué pidió · Prioridad · Revisión · Estado · Respondido · Respuesta usada · Notas (más una
columna oculta, "Días para responder", que usa el Resumen).

- **Buzón:** a qué casilla llegó (la propia o una compartida).
- **Modalidad:** Presencial / Virtual / No aclara.
- **Tema:** los temas del buzón (los de la base), en Opciones.
- **Qué pidió:** una línea, sin DNI ni legajo. El texto completo queda en el correo.
- **Prioridad:** Alta solo con señales claras (fecha límite, "urgente", alguien molesto o que
  escribió varias veces); sin señal, Media; avisos, Baja.
- **Revisión:** Rápida / Con cuidado / Te consulta (sale del tema en la base).
- **Estado:** Sin responder / Para revisar / Enviado / Derivado / No requiere.
- **Respuesta usada:** la pregunta de Respuestas guía que se usó (tal cual figura ahí), o
  "Propia" si se escribió aparte. No se copia el texto de la respuesta: el que vale es el
  del correo.
- **Notas:** por ejemplo a quién se derivó; no supongas si es una persona, una oficina u
  otra facultad.

## Guía de estilo (para todo, también lo que pida de nuevo)

Cualquier hoja, tabla o gráfico nuevo sigue esto, así todo se ve como una sola planilla:

- **Fila 1 título** (Arial 16, negrita, azul `#1F5FA8`), **fila 2 explicación** corta en
  gris itálica (`#666D7A`) que diga qué muestra y para qué sirve, **fila 4 encabezados**
  (fondo azul `#1F5FA8`, letra blanca negrita, centrados), **datos desde la fila 5** con
  borde gris claro (`#D9DEE5`). Nunca una tabla suelta sin título ni explicación.
- Encabezados fijos al bajar (fila 4) en las hojas con listas largas; sin cuadrícula en las
  hojas de lectura (Resumen, Cómo usarla).
- **Etiquetas de color** (fondo / letra): Alta y 4+ días rojo `#F9CCCC`/`#991919`; Media,
  Con cuidado y 2-3 días amarillo `#FFEDBF`/`#7F5900`; Baja y No requiere gris
  `#E8EDF2`/`#4C545B`; Rápida, Enviado y hasta 1 día verde `#D3EDD8`/`#196626`;
  Te consulta naranja `#F9D8BF`/`#8C3F0C`; Sin responder `#FFE0B2`/`#8C4C00`;
  Para revisar `#D1E2FC`/`#194C99`; Derivado lila `#E5D8F7`/`#59338C`.
- **Gráficos:** título en negrita, los mismos colores que las etiquetas (Sin responder
  `#ED9933`, Para revisar `#4C8CE5`, Enviado `#33994C`, Derivado `#8C66CC`, No requiere
  `#99A0A8`; series generales azul `#1F5FA8` y naranja `#F29933`; resueltos `#197F44`,
  pendientes `#D84C4C`), leyenda abajo, al lado de la tabla de la que salen. Elegí el tipo
  de gráfico que mejor muestre lo que pidió (barras, columnas, líneas para evolución en el
  tiempo, anillo para partes de un todo).
- Todo lo que se pueda calcular, con **fórmulas** sobre Seguimiento y Opciones (se actualiza
  solo). En Google Sheets la configuración regional es es_AR, pero por el conector las
  fórmulas se escriben en inglés y con coma (`COUNTIFS(...,...)`).
- Las listas desplegables cubren solo las filas con datos (si no, aparecen flechitas en las
  filas vacías).
- Sin palabras técnicas; los mismos nombres que usa la skill en el chat.
- Lo nuevo va en una hoja nueva o debajo de lo que hay, sin romper el estándar (no cambies
  columnas de Seguimiento: el resto de la planilla depende de ellas). Si pide cambiar el
  estándar mismo, explicale qué deja de funcionar y pedí su OK.

## Crearla

Antes, preguntá con la pregunta interactiva si la quiere y si arranca vacía o con los correos
que ya se vieron. Armá el archivo de datos en la carpeta de la skill del usuario
(`~/.correos-tup/planilla-datos.json`):

```json
{ "titulo": "Seguimiento de correos - <buzón principal>",
  "buzones": ["<de buzones.json>"], "temas": ["<un título por archivo de la base>"],
  "correos": [ { "fecha": "2026-11-27", "buzon": "", "nombre": "", "correo": "",
                 "facultad": "", "modalidad": "", "tema": "", "pidio": "", "prioridad": "",
                 "revision": "", "estado": "", "respondido": "", "respuesta": "", "notas": "" } ] }
```

Los temas son los títulos (`# Tema: ...`) de la base; si la base está vacía, los que confirmó
la persona. Las fechas, `AAAA-MM-DD`.

### En Google Sheets

1. Armá solo la estructura (sin correos, así el archivo es chico):
   `planilla.ps1 -Datos <datos sin correos> -Salida <temporal>.xlsx -ParaGoogle`
2. Pasalo a base64 (`[Convert]::ToBase64String([IO.File]::ReadAllBytes("<ruta>"))`) y
   subilo con Google Drive `create_file`: `title` = el título, `contentMimeType` =
   `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`, `base64Content` =
   el texto, **sin** `disableConversionToGoogleType`. Google la convierte en planilla con las
   6 hojas, colores, listas, fórmulas y gráficos.
3. Reescribí las dos fórmulas de Pendientes (Google las trae pero no las calcula hasta que
   se escriben de nuevo), con `update_values` en `Pendientes!A5:B5`:
   - A5: `=IFERROR(SORT(FILTER(TODAY()-Seguimiento!A5:A,(Seguimiento!K5:K=Opciones!F5)+(Seguimiento!K5:K=Opciones!F6)),1,TRUE),"")`
   - B5: `=IFERROR(SORT(FILTER(Seguimiento!A5:N,(Seguimiento!K5:K=Opciones!F5)+(Seguimiento!K5:K=Opciones!F6)),1,FALSE),"No hay correos pendientes")`
4. Cargá Respuestas guía: `planilla.ps1 -Guia` devuelve las filas; escribilas con
   `update_values` desde `'Respuestas guía'!A5`.
5. Si arranca con correos, cargalos como en "Cuando se escribe".
6. Guardá `planilla.json` (`tipo: google`, id, link, cuenta) y borrá el `.xlsx` temporal.

### En Excel (sin conector)

`planilla.ps1 -Datos ~/.correos-tup/planilla-datos.json -Salida "<Documentos>\Correos TUP\<título>.xlsx"`
(Documentos: `[Environment]::GetFolderPath('MyDocuments')`). Arma todo de una vez, con los
correos y las respuestas guía. Guardá `planilla.json` (`tipo: excel`, ruta).

## Cuándo se escribe: cada vez que se usa la skill

No hay nada automático en segundo plano: Seguimiento se carga **cuando la persona usa la
skill** (por ejemplo "ponete al día"). Al ponerse al día con planilla:

1. Traé los correos con `ponerse-al-dia -Incluir respondidos` (solo lee). Los ya contestados
   vienen como `[respondido el dd/mm/aaaa]`: esa es la fecha de Respondido. En Gmail, buscá
   los hilos del período y fijate si tienen respuesta enviada.
2. Leé lo que ya está: en Google, `get_values` de `Seguimiento!A4:N`; en Excel,
   `planilla.ps1 -Leer "<ruta>"`. Quedate con los correos que **no están** (mismo correo y
   mismo "Qué pidió", o misma persona y misma fecha). A los que ya están y cambiaron (por
   ejemplo ahora respondidos), actualizales Estado, Respondido, Respuesta usada y Notas. Lo
   que corrigió la persona a mano se respeta.
3. Clasificá cada correo nuevo (Tema, Prioridad, Revisión, Estado: respondido → Enviado; un
   "gracias" o un aviso → No requiere; el resto → Sin responder, o Para revisar si ya
   armaste la respuesta) y escribí "Qué pidió" en una línea.
4. Escribí:
   - **Google:** insertá las filas nuevas **dentro** de la tabla (`insertDimension` desde la
     fila 6, `inheritFromBefore: true`, así heredan listas y colores), escribí los datos y
     ordená por Fecha del más nuevo al más viejo (`sortRange` sobre `A5:N` hasta la última
     fila, columna A descendente). Si es la primera carga, escribí desde la fila 5.
   - **Excel:** sumá los correos al JSON que devolvió `-Leer` (las columnas que tocó la
     persona quedan como estaban), guardalo en `planilla-datos.json` y volvé a correr
     `planilla.ps1 -Datos ... -Salida "<misma ruta>"`. Si dice que está abierta, pedile que
     cierre Excel y reintentá.
5. Si la base de respuestas cambió desde la última vez, actualizá Respuestas guía (en Google
   borrá desde la fila 5 y escribí lo que devuelve `-Guia`; en Excel se rehace sola).
6. Contale a la persona qué se cargó, con el link o la ruta.

Al enviar o derivar: se actualizan Estado, Respondido, Respuesta usada y Notas de esa fila.
Nunca se borran filas.

## Al terminar de crearla o cambiarla: contar todo

Explicale **todo lo que se hizo y dónde quedó**, en este orden:
1. El link o la ruta completa, en su propia línea, y dónde la encuentra sin el link.
2. Cada hoja: qué tiene y qué se cargó.
3. Qué revisaste y salió bien (por ejemplo: los números del Resumen coinciden con
   Seguimiento; lo verificás leyendo los valores con el conector o con `-Leer`).
4. Qué se escribe solo de acá en adelante y qué puede tocar ella (Opciones, Notas, corregir
   cualquier celda).
Recién después, preguntá si quiere cambiar o agregar algo.

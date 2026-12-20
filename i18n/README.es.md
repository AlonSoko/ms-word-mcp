<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <strong>Español (es)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ms-word-mcp/"><img src="https://img.shields.io/pypi/v/ms-word-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ms-word-mcp"><img src="https://static.pepy.tech/personalized-badge/ms-word-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ms-word-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center">
  <strong>Control de Microsoft Word en tiempo real en Windows y macOS:<br>un servidor MCP con <!--tools-->108<!--/tools--> herramientas que trabaja en el documento a tu lado.</strong>
</p>

<p align="center">
  🧩 Uno de los tres proyectos hermanos para las apps de Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **No es un producto de Microsoft.** ms-word-mcp es un proyecto independiente y de código abierto. No lo crea, respalda, patrocina ni da soporte Microsoft, y no tiene ninguna relación con Microsoft. Microsoft, Word, Microsoft 365 y Office son marcas comerciales del grupo de empresas Microsoft; aparecen aquí solo para nombrar el software con el que trabaja este proyecto.

Un servidor MCP (Model Context Protocol) que da a los agentes de IA control sobre un Microsoft Word en ejecución, mediante COM en Windows y Apple Events en macOS. A diferencia de las bibliotecas que trabajan con archivos, como python-docx, trabaja en el Word que tienes abierto, y puedes seguir escribiendo mientras él escribe en otra parte del mismo documento.

> **Estado:** estable (1.x). Los nombres de las herramientas, sus argumentos y los ajustes siguen funcionando en todas las versiones 1.x. Consulta [Lo que mantiene 1.x](#-lo-que-mantiene-1x).

## 🎬 Demostración

Un agente redactando una propuesta de dos páginas en una ventana de Word abierta (a 4x):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Características principales

- **Trabaja a tu lado**: cada escritura pasa por un rango, nunca por tu cursor ni tu selección. La ventana se desplaza hasta lo que cambió
- **Vuelve a leer tras cada escritura**: un resultado dice lo que Word contiene ahora de verdad, y enumera bajo `warnings` lo que no se aplicó
- **Todos los sistemas de escritura**: el texto latino, el de Asia oriental (chino, japonés, coreano) y el de escritura compleja (árabe, hebreo...) tienen cada uno su propia fuente; el espaciado de cuadrícula, el ruby, los signos de énfasis, el texto vertical y la numeración de ancho completo vienen incluidos
- **Primero los estilos**: cada propiedad de carácter y de párrafo se puede definir en un estilo además de en el texto, así que el aspecto de un documento se define una sola vez
- **Ecuaciones**: a partir de LaTeX o UnicodeMath, construidas por el propio editor de ecuaciones de Word y numeradas (1), (2)... en el margen derecho con campos que se renumeran solos
- **Ve la página**: `word_get_page_image` le da al modelo una imagen de una página tal como Word la compone, sin capturar tu pantalla
- **Seguro de forma predeterminada**: las macros quedan desactivadas mientras se abre un documento, y los campos que llegan fuera del documento se rechazan salvo que los permitas
- **Windows y macOS**: las mismas herramientas, argumentos y respuestas; cuando Word para Mac no puede hacer algo, la herramienta lo dice

## 📋 Requisitos

- Windows 10 u 11, o macOS
- Microsoft Word (Microsoft 365 o 2021 y posteriores)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

En macOS, la primera llamada a una herramienta muestra el aviso de automatización del sistema, y hay que permitir Word ahí una vez. Consulta [Compatibilidad con macOS](#macos-support) para ver qué cambia.

## 🚀 Primeros pasos

Configuración estándar; funciona en Claude Desktop, Cursor, `.mcp.json` y la mayoría de los demás clientes MCP:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["ms-word-mcp"]
    }
  }
}
```

### Claude Code

**Ámbito de usuario** (disponible en todos los proyectos)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Ámbito de proyecto** (se guarda en `.mcp.json` y se comparte con tu equipo)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

O añádelo a mano en `~/.cursor/mcp.json` con la configuración estándar de arriba.

### Claude Desktop

Edita `claude_desktop_config.json` con la configuración estándar de arriba. Está en `%APPDATA%\Claude\` en Windows y en `~/Library/Application Support/Claude/` en macOS.

### Codex

Edita `~/.codex/config.toml`:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### Desde el código fuente

```bash
git clone https://github.com/ykuwai/ms-word-mcp.git
cd ms-word-mcp
uv sync
```

```json
{
  "mcpServers": {
    "word": {
      "command": "uv",
      "args": ["--directory", "/path/to/ms-word-mcp", "run", "ms-word-mcp"]
    }
  }
}
```

## 🛠️ Categorías de herramientas

Documentos, lectura, escritura, formato, estilos, listas, tablas, imágenes, títulos y referencias cruzadas, la página, ecuaciones, formas e imágenes flotantes, notas al pie y notas al final, comentarios, ortografía y una revisión del documento, hipervínculos y marcadores, campos y tablas de contenido, la vista, una imagen de una página, y deshacer.

La lista completa de herramientas, por categoría, está en [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md). Los comentarios aún no aparecen ahí.

## 💡 Ejemplos de instrucciones

Describe lo que quieres con tus propias palabras; no hace falta escribir código.

**Sencillo**: solo el tema

> *"Escribe un memorando de una página que anuncie el paso a una semana laboral de cuatro días."*

**Con un aspecto**: tema y estilo

> *"Escribe una propuesta de dos páginas para una nueva biblioteca en la oficina. Texto con serifa, títulos en azul marino y una tabla con los costos."*

**Corregir lo que ya existe**: un documento abierto

> *"Abre report.docx. Los títulos son solo texto en negrita y las viñetas están escritas a mano: conviértelos en títulos y listas de verdad, y luego añade una tabla de contenido."*

**Composición en japonés**

> *"Compón este aviso en japonés vertical en A4, 40 caracteres por 30 líneas, con ruby en los nombres difíciles."*

**Matemáticas**

> *"Añade la densidad de la distribución normal como ecuación numerada después del segundo párrafo, y haz referencia a ella por su número en el texto."*

**Palabras clave que ayudan:**

| Aspecto | Palabras clave / frases | Qué hace |
|---|---|---|
| **Estructura** | `títulos de verdad` · `tabla de contenido` · `secciones numeradas` | Usa los estilos y campos de Word, así que la navegación y los números de página funcionan |
| **Aspecto** | `texto con serifa` · `títulos en azul marino` · `Yu Mincho para el japonés` | Define el aspecto en los estilos, una vez para todo el documento |
| **Página** | `A4` · `dos columnas` · `40 caracteres por 30 líneas` · `números de página al pie` | Define el papel, los márgenes, las columnas y la cuadrícula del documento |
| **Tablas** | `tabla con los costos` · `combina el encabezado` · `sombrea la primera fila` | Crea la tabla con todas sus celdas a la vez y luego le da formato |
| **Imágenes y formas** | `pon un título a cada figura` · `ajusta el texto alrededor` · `detrás del texto` | Añade títulos y referencias cruzadas, o hace flotar imágenes y formas |
| **Revisión** | `comprueba cómo se ve cada página` | Hace que el modelo mire las imágenes de las páginas y corrija la composición |

## 🔍 Funciones en detalle

### 🎯 Elegir el documento

`word_activate_document` elige el documento sobre el que trabajan todas las llamadas posteriores, sea cual sea la ventana que está al frente. La elección es un único valor para todo el servidor, y un cliente como Claude Desktop pasa todas las conversaciones por un mismo servidor, así que pasa `document` en cada llamada cuando varias conversaciones trabajan a la vez. Se aplica solo a esa llamada y acepta una ruta completa o un nombre de archivo. Un documento que no está abierto es un error, nunca se recurre a otro.

### ✍️ Trabajar a tu lado

Las escrituras pasan por rangos, así que tu cursor y tu selección se quedan donde están. Cada escritura desplaza la ventana del documento hasta lo que cambió; con una segunda ventana del documento (Vista > Nueva ventana), la última lo sigue y la primera se queda donde estás tú. Para que ninguna ventana se mueva, pide al asistente que deje de seguir las ediciones (llama a `word_follow_edits`), en cualquier momento de una conversación; `WORD_FOLLOW_EDITS=off` inicia el servidor así. En Windows on ARM (Word ejecutándose como x64 bajo emulación), se ha visto a Word cerrarse de vez en cuando en su propio código de composición tras ese desplazamiento en un documento con saltos de sección (#44); no se vio en un PC x64 en 18 rondas de los mismos pasos. Si Word se cierra así en tu equipo, desactiva el seguimiento.

En Windows, cada llamada a una herramienta es un solo paso de Deshacer en Word cuando el documento es el activo; si no, el resultado lo indica bajo `undo`.

### ✅ Respuestas en las que puedes confiar

Cada escritura vuelve a leer lo que Word contiene ahora. Un resultado con `warnings` se aplicó solo en parte, y los avisos dicen qué no se aplicó. Un resultado con `error` no cambió nada, salvo que diga lo contrario.

Cada miembro y constante se comprueba con la documentación de Microsoft ([docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)), y lo que la documentación no dice se mide en un Word real ([docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)).

### 🌏 Todos los sistemas de escritura

- **Tres fuentes en todo el texto**: latina, de Asia oriental y de escritura compleja se definen por separado
- **Composición de Asia oriental**: espaciado en líneas de cuadrícula, sangrías en anchos de carácter, reglas de salto de línea, puntuación colgante, signos de énfasis, texto vertical, tate-chu-yoko (números en horizontal dentro de texto vertical, `horizontal_in_vertical` de `word_format_text`) y ruby (furigana) con `word_add_ruby`, que se quita de nuevo con `word_remove_ruby`
- **Numeración de listas**: dígitos de ancho completo, ①, 一, ア, 가, א, α, а y más

### 🎨 Estilos

`word_set_style` define cualquier propiedad de carácter y de párrafo en un estilo; `word_format_text` y `word_set_paragraph_format` aceptan las mismas propiedades para las excepciones. Los nombres integrados en inglés ("Normal", "Heading 1", "TOC 1"...) funcionan en Word en cualquier idioma.

Texto de derecha a izquierda (hebreo, árabe): `direction: "right_to_left"` en los párrafos o en un estilo. Word mantiene la alineación al inicio o al final de un párrafo cuando cambia su dirección, así que da `alignment` en la misma llamada para elegir el lado; el resultado indica cuándo el lado se invirtió. La nueva dirección de un estilo llega a los párrafos que solo tienen ese estilo (Word los deja como estaban y escribe en cada uno la dirección anterior; el servidor les da la nueva). Su idioma se marca con `word_set_language`, que define el idioma de escritura compleja de Word para el hebreo y el árabe; un estilo no puede tener uno. Un párrafo que empieza con un número puede perder el espacio que lo sigue: una marca de derecha a izquierda (U+200F) al inicio del texto lo conserva.

### 🧮 Ecuaciones

`word_insert_equation` acepta LaTeX o UnicodeMath y hace que el propio editor de ecuaciones de Word la construya. Con `numbered`, el número se sitúa en el margen derecho y es un campo, así que insertar una ecuación renumera las demás. `word_insert_inline_equation` coloca una entre las palabras de un párrafo, al inicio o al final de su texto o en lugar de un marcador; `word_get_equation` y `word_set_equation` llegan a ella por su posición en el párrafo (`nth`). Con `chapter`, las ecuaciones numeradas y los títulos (`word_insert_caption`) se cuentan dentro de cada capítulo, (2.1) y Figura 2.1, y el número del capítulo se toma del título numerado que los precede.

### 🗂️ Controles de contenido

`word_list_content_controls`, `word_insert_content_control`, `word_set_content_control` y `word_delete_content_control` leen y escriben los cuadros etiquetados que las plantillas, los formularios y los complementos guardan en un documento: su texto, etiqueta, título y bloqueos. Una etiqueta de decenas de miles de caracteres, como las que usan los complementos para guardar sus datos, pasa completa. `word_insert_content_control` con `around` convierte texto que ya está en el documento en el de un control, con su formato incluido. En el Mac pasan por el [puente VBA](#the-vba-bridge), porque los scripts de Word para Mac no tienen controles de contenido.

`word_unlink_fields` convierte los campos en el texto que muestran, con su formato tal cual: los de un tipo (`kind`) o aquellos cuyo código contiene un texto (`contains`), en el texto principal, las notas al pie y las notas al final.

### 🖼️ Formas e imágenes flotantes

`word_insert_shape`, `word_insert_text_box`, `word_insert_line` y `word_insert_floating_picture` añaden objetos con ajuste del texto, posición, orden de capas, relleno, línea y texto. `word_set_shape` los cambia después, recorta y atenúa imágenes, pasa una imagen de flotante a en línea con el texto y viceversa, y ancla una forma a otro párrafo (`anchor_to`). Con `header_footer` van en un encabezado o un pie de página, como un logotipo o una línea en cada página (en el Mac, una imagen flotante ahí pasa por el [puente VBA](#the-vba-bridge)).

### 📄 Ver una página

`word_get_page_image` devuelve una página tal como Word la compone, para que el modelo pueda comprobar una composición que la lectura del texto no puede mostrar. En Windows la página sale directamente de Word. En macOS, Word guarda un PDF por un momento y la página se dibuja a partir de él. Ninguno de los dos captura la pantalla.

## ⚙️ Configuración avanzada

| Variable | Valor predeterminado | Qué hace |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` lista tres herramientas que llegan al resto; `full` lista todas las herramientas. |
| `WORD_FOLLOW_EDITS` | `on` | Desplaza la ventana del documento hasta cada cambio. `word_follow_edits` lo activa o desactiva mientras el servidor está en ejecución. |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | Permite los campos que llegan fuera del documento: INCLUDETEXT, INCLUDEPICTURE, INCLUDE, LINK, IMPORT, RD, EMBED, DATABASE, DDE, DDEAUTO, MACROBUTTON, PRINT, ASK, FILLIN. Desactivado, `word_insert_field` los rechaza y `word_update_fields` deja tal cual los que ya están en un documento. Activado, Word puede detenerse y preguntarte por ellos en un cuadro de diálogo propio, y la herramienta espera hasta que respondas. |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | Permite archivos indicados con una ruta de red (`\\server\share\...`). Desactivado, se rechazan: guardar en una envía el documento a ese servidor, e incluso comprobar si el archivo existe se conecta a él con tus credenciales. |
| `WORD_VBA_BRIDGE` | `on` | Carga en Word el puente VBA del servidor: unas pocas macros que leen párrafos y buscan y reemplazan en una sola llamada, y que en el Mac dan a los comentarios sus respuestas y su estado de resuelto. Desactivado, todo se lee como antes, más despacio, y en el Mac se rechaza responder a un comentario o resolverlo. Consulta [El puente VBA](#the-vba-bridge). |
| `WORD_EXTENSIONS` | off | Carga extensiones para complementos de Word de terceros, por nombre (`mendeley`), separados por comas, o `all`. Desactivado de forma predeterminada. Consulta [docs/EXTENSIONS.md](../docs/EXTENSIONS.md). |
| `WORD_MAC_FILES_DIR` | la carpeta del documento | macOS: dónde escribe Word, por un momento, el PDF a partir del cual se dibuja la imagen de una página. De forma predeterminada, la propia carpeta del documento, o la carpeta propia de Word para un documento que nunca se ha guardado. |

Defínelas en el `env` del servidor:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["ms-word-mcp"],
      "env": { "WORD_FOLLOW_EDITS": "off" }
    }
  }
}
```

### La lista de herramientas: modo catálogo

Un cliente envía la descripción de cada herramienta que lista con cada petición, y las descripciones de estas herramientas suman unos 180 000 caracteres. De forma predeterminada, el servidor lista en su lugar tres herramientas, unos 2500 caracteres, y el modelo llega al resto a través de ellas:

| Herramienta | Qué hace |
|---|---|
| `word_describe` | Sin nombres, la lista de todas las herramientas, una línea por cada una. Con nombres, su descripción completa y sus argumentos. |
| `word_run` | Ejecuta una herramienta: `{"tool": "word_insert_paragraphs", "params": {...}}`. |
| `word_run_steps` | Ejecuta varias en orden, en una sola llamada. Un paso puede usar lo que respondió uno anterior: `"$prev.key"` es el `key` del paso anterior, `"$2.inserted.0.index"` el del segundo paso. El primer paso que falla termina la ejecución e indica por qué. |

Las herramientas en sí son las mismas. Lo que se pierde en modo catálogo es el control por herramienta en el cliente: aprobar o bloquear una herramienta por su nombre se aplica a las tres herramientas de arriba y no a cada una. Un cliente que depende de eso define `WORD_TOOL_MODE=full`.

### Cuando Word está ocupado

Las llamadas llegan a Word de una en una, en el orden en que se pidieron. Cuando Word tiene abierto un cuadro de diálogo o un menú, una llamada espera hasta 15 segundos a que se cierre y luego responde que Word está ocupado. Una llamada que sigue en ejecución pasados 45 segundos en Windows o 69 en macOS se abandona, y el servidor continúa con la siguiente. Las herramientas que pueden tardar más, como una búsqueda y reemplazo grande, se detienen a tiempo y responden `complete: false` con un aviso, para que se puedan volver a llamar.

Si Word no está en ejecución, `word_create_document` y `word_open_document` lo inician; las demás herramientas responden que no está en ejecución.

<a id="the-vba-bridge"></a>

### El puente VBA

Leer un párrafo mediante COM o Apple Events pregunta a Word una vez por cada propiedad, y 200 párrafos tardaban de 8 a 27 segundos. El servidor incluye una plantilla de Word, `ms-word-mcp-bridge.dotm`, cuyas macros los leen dentro de Word en una sola llamada. Las macros son el código fuente de [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas), y una prueba comprueba que la plantilla se generó a partir de él.

| `word_get_paragraphs`, 200 párrafos | Sin el puente | Con él |
|---|---|---|
| Windows | 8,1 s; 11,7 s con `detail` | 0,28 s; 0,30 s con `detail` |
| macOS | 6,9 s; 26,9 s con `detail` | 0,45 s; 0,53 s con `detail` |

`word_find_replace` también pasa por él: 3000 coincidencias se reemplazan en una sola llamada, en 2,4 s en Windows y 7,4 s en macOS, donde antes una llamada llegaba a 740 y 1249 de ellas. En macOS además trae las búsquedas con comodines, y todo el reemplazo se convierte en un solo paso de Deshacer.

Las respuestas son las mismas, y en el Mac `detail` da ahora lo mismo que en Windows (la negrita de un párrafo mixto se lee como mixta, y los colores del tema y automáticos como ninguno). En el Mac, el puente también llega a lo que les falta a los scripts de Word para Mac: las respuestas y el estado de resuelto de los comentarios, añadir columnas a una tabla, crear un estilo, la dirección del párrafo y las tabulaciones, el tamaño de la escritura compleja y el color de un subrayado, y el texto alternativo y el anclaje vertical de una forma.

La primera llamada que necesita la plantilla la convierte en plantilla global del Word con el que habla el servidor, y el servidor la quita de nuevo cuando se detiene, así que tu Word queda como estaba. En Windows se añade desde el paquete con `AddIns.Add`. Los scripts de Word para Mac no pueden añadir una, así que la plantilla se copia a la carpeta propia de Word, se abre por un momento (lo que crea un documento nuevo a partir de ella), y la macro de ese documento añade la plantilla y se cierra. Si no se puede usar el puente, por ejemplo porque una directiva desactiva las macros, las herramientas leen como antes y `word_get_app_info` dice por qué en `vba_bridge`; `vba_bridge_version` da la versión de la plantilla.

En macOS 14 y posteriores, escribir en la carpeta de otra app requiere el permiso del usuario: la app bajo la que se ejecuta el servidor (una terminal para Claude Code, la propia Claude para la app de escritorio de Claude) necesita Acceso total al disco (Ajustes del Sistema > Privacidad y seguridad > Acceso total al disco) y luego un reinicio. Sin él no se puede cargar el puente, y `vba_bridge` lo indica y nombra la app.

### 🔒 Seguridad

El servidor se ejecuta en tu equipo con tus permisos y habla con un único cliente local mediante stdio; no abre ningún puerto ni hace ninguna petición de red por su cuenta.

Una IA que usa estas herramientas puede leer y cambiar cualquier documento abierto en Word, abrir cualquier archivo que Word pueda abrir, y guardar o incrustar archivos en cualquier lugar donde tu cuenta pueda escribir o leer. El texto dentro de un documento, una página web o la respuesta de otra herramienta puede intentar dirigir a la IA, así que revisa lo que hace con documentos que recibiste de otras personas, y aprueba sus llamadas a herramientas cuando eso importe.

Lo que hace el servidor al respecto:

- Las macros se desactivan mientras abre un documento o crea uno a partir de una plantilla. De lo contrario, Word las ejecutaría. El documento sigue abierto con las macros desactivadas.
- Las únicas macros que ejecuta son las suyas, de la plantilla del puente incluida en el paquete, y solo hacen lo que piden las herramientas: leer párrafos, buscar y reemplazar, trabajar con comentarios y, en el Mac, aplicar el formato al que no llegan sus scripts. `WORD_VBA_BRIDGE=off` las deja fuera.
- Los campos que llegan fuera del documento se rechazan y se dejan tal cual, salvo que definas `WORD_ALLOW_ACTIVE_FIELDS`.
- Las rutas de red se rechazan, salvo que definas `WORD_ALLOW_NETWORK_PATHS`.
- Un vínculo nuevo apunta a http, https, mailto o tel, o a una ruta relativa al documento. Un vínculo que el documento ya tiene se deja como está.

Lo que no hace: un documento abierto mediante estas herramientas no recibe la Vista protegida de Word, así que abre solo documentos que abrirías tú mismo.

Para informar de una vulnerabilidad, consulta [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Lo que mantiene 1.x

Desde 1.0, esto sigue funcionando en todas las versiones 1.x:

- **Los nombres de las herramientas y sus argumentos.** Se añaden herramientas y argumentos opcionales nuevos; ninguno se renombra, se elimina ni pasa a ser obligatorio.
- **Los campos de lo que devuelve una herramienta.** Pueden aparecer campos nuevos; los existentes conservan su nombre y su significado.
- **El modo catálogo:** `word_describe`, `word_run` y `word_run_steps`, con `$prev` y `$N` en los pasos.
- **Los ajustes** de [Configuración avanzada](#-configuración-avanzada), por nombre, valor y valor predeterminado.

Lo que vaya a desaparecer se marca primero como obsoleto en su descripción y en las notas de la versión, sigue funcionando y no se elimina antes de 2.0.

No se incluyen: la redacción de mensajes y avisos, las macros internas del puente VBA (el ajuste `WORD_VBA_BRIDGE` sí se incluye), las extensiones para complementos de terceros, que siguen al complemento, y lo que Word hace de forma distinta de una versión a otra.

<a id="macos-support"></a>

## 🍎 Compatibilidad con macOS

Las mismas herramientas, los mismos argumentos, las mismas respuestas. Lo que cambia es a qué llegan los scripts de Word para Mac, y cuando no llegan a algo, la herramienta lo dice.

Solo mediante el [puente VBA](#the-vba-bridge), porque los scripts de Word para Mac no llegan a ello (sin él, las herramientas lo dicen):

- `word_insert_table_columns`, crear un estilo y vincular un estilo a una numeración
- La dirección del párrafo (de derecha a izquierda) y las tabulaciones
- El tamaño del texto de escritura compleja y el color de un subrayado
- `quick_style` y `priority` de un estilo
- El texto alternativo de una forma flotante, y dónde se sitúa el texto de arriba abajo dentro de ella
- Agrupar formas y desagruparlas (`word_group_shapes`, `word_ungroup_shape`), y los `members` de un grupo en `word_list_shapes`
- Una imagen flotante en un encabezado o un pie de página
- Los controles de contenido (`word_list_content_controls` y las demás)
- Los campos de las notas al pie y las notas al final, convertidos en su texto (`word_unlink_fields`)
- Las respuestas a los comentarios y su estado de resuelto, las búsquedas con comodines, y el texto añadido después de una ecuación que termina el documento

Diferencias menores:

- Cada cambio es su propio paso de Deshacer, porque los scripts de Word para Mac no pueden agruparlos. Las herramientas lo indican en sus resultados. Un reemplazo mediante el [puente VBA](#the-vba-bridge) es un solo paso.
- La primera carga del [puente VBA](#the-vba-bridge) abre durante un segundo aproximadamente un documento creado a partir de su plantilla, y deja la plantilla y un archivo de bloqueo en la carpeta propia de Word.
- Word para Mac está aislado (sandbox): escribe sin preguntar solo dentro de `~/Library/Containers/com.microsoft.Word/Data/Documents`, y guardar en otro lugar puede hacer que Word pida acceso.
- Word te pregunta por cada archivo que está fuera de su propia carpeta, así que `word_insert_picture` pone por un momento una copia en la carpeta de Word y la lee ahí. La primera vez, macOS puede preguntar una vez si la app en la que se ejecuta el servidor puede usar los datos de Word.
- `word_get_page_image` hace que Word guarde por un momento un PDF junto al documento. Para un documento que nunca se ha guardado, el PDF va a la carpeta propia de Word, y macOS puede hacer la misma pregunta.
- Word para Mac crea una tabla solo en el documento activo, así que insertar una tabla trae su documento al frente por un momento y luego devuelve el que estaba activo antes.

## 🧩 Proyectos hermanos

Word MCP es uno de los tres proyectos hermanos que dan a los agentes de IA las apps de Office abiertas en tu propio equipo. Están hechos de la misma manera: cada uno controla la app real abierta en tu escritorio (por COM en Windows y por Apple Events en macOS), funciona en las dos plataformas y presenta sus herramientas en modo catálogo. Úsalos juntos para toda la suite de Office:

| Proyecto | App | Instalación | Mantenedor |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (este proyecto) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Por ejemplo, un mismo agente puede leer las cifras de un informe de Word, convertirlas en diapositivas en PowerPoint y dejar en Outlook un borrador con la presentación adjunta.

## 🤝 Contribuir

Las pull requests son bienvenidas. Deben partir de `develop`, tratar un solo tema e incluir pruebas.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

La prueba en vivo crea un documento, ejecuta las herramientas sobre él, imprime PASS o FAIL para cada paso, exporta un PDF y cierra el documento. No toca ningún otro documento.

En Windows, mientras un cliente tiene el servidor en ejecución, `uv sync` no puede reemplazar `.venv\Scripts\ms-word-mcp.exe`; ejecuta las pruebas con `uv run --no-sync`, o detén antes el servidor.

## 📄 Licencia

MIT

## 🙏 Créditos

- [@AlonSoko](https://github.com/AlonSoko): uno de los principales colaboradores, con decenas de pull requests
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp): el diseño en el que se basa este servidor
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk): framework para servidores MCP
- [pywin32](https://github.com/mhammond/pywin32): automatización COM en Windows
- [appscript](https://github.com/hhas/appscript): puente de Apple Events para macOS
- [Model Context Protocol](https://modelcontextprotocol.io/): de Anthropic

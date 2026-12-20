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
- **Ve la página** — El modelo puede mirar una imagen de la página tal como Word la compone, sin capturar tu pantalla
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

## ⚙️ Configuración avanzada

Se configuran en el `env` del servidor.

| Variable | Predeterminado | Qué hace |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` lista tres herramientas (`word_describe`, `word_run`, `word_run_steps`) que dan acceso a todas las demás, lo que ahorra gran parte de la ventana de contexto. `full` lista cada herramienta con su propio nombre, para clientes que aprueban o bloquean herramientas una a una |
| `WORD_FOLLOW_EDITS` | `on` | `off` deja la ventana donde la pusiste mientras el modelo escribe. También puedes pedir al asistente que deje de seguir los cambios en cualquier momento |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` permite campos que llegan fuera del documento, como INCLUDETEXT, LINK y DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` permite archivos en rutas de red |
| `WORD_VBA_BRIDGE` | `on` | Carga en Word unas pocas macros propias del servidor. Leen y reemplazan texto mucho más rápido y, en macOS, alcanzan lo que los scripts de Word para Mac no alcanzan. `off` las deja fuera |
| `WORD_EXTENSIONS` | desactivado | Carga compatibilidad con complementos de Word de terceros por nombre (`mendeley`) o `all`. Consulta [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | la carpeta del documento | En macOS, dónde escribe Word por un momento el PDF del que se dibuja la imagen de una página |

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

### 🔒 Seguridad

El servidor se ejecuta en tu equipo con tus permisos. No abre ningún puerto ni hace peticiones de red por su cuenta. Una IA que lo use puede leer y cambiar cualquier documento abierto en Word, y el texto de un documento puede intentar dirigirla, así que revisa lo que hace con documentos que te envió otra persona. Las macros siguen desactivadas mientras se abre un documento, las únicas macros que ejecuta el servidor son las suyas, y los campos y rutas de red que llegan fuera del documento se rechazan salvo que los permitas arriba. Un documento abierto a través del servidor no recibe la Vista protegida de Word, así que abre solo documentos que abrirías tú. Para informar de una vulnerabilidad, consulta [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Lo que mantiene 1.x

Los nombres de las herramientas y sus argumentos, los campos que devuelve una herramienta, el modo catálogo y los ajustes de arriba siguen funcionando en todas las versiones 1.x. Pueden añadirse cosas nuevas. Lo que vaya a desaparecer se marca primero como obsoleto, sigue funcionando y no se elimina antes de la 2.0. El texto de los mensajes, las macros en sí y las extensiones para complementos de terceros no están cubiertos.

<a id="macos-support"></a>

## 🍎 Compatibilidad con macOS

Las mismas herramientas funcionan en macOS. Donde los scripts de Word para Mac no llegan, como los controles de contenido, las respuestas a comentarios, agrupar formas o los párrafos de derecha a izquierda, las macros del servidor lo cubren, y sin ellas la herramienta lo dice.

- Cada cambio es su propio paso de Deshacer
- Word para Mac funciona en un entorno aislado, así que guardar fuera de su propia carpeta puede hacer que Word pida acceso, y macOS puede preguntar una vez si la aplicación del servidor puede usar los datos de Word
- En macOS 14 y posteriores, la aplicación que ejecuta el servidor necesita Acceso total al disco para cargar las macros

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

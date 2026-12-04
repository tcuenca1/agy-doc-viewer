# Agy Doc Viewer

[![Licencia: MIT](https://img.shields.io/badge/Licencia-MIT-blue.svg?style=flat)](./LICENSE)
[![TypeScript](https://img.shields.io/badge/TypeScript-5.x-3178C6.svg?style=flat)](https://www.typescriptlang.org/)
[![MCP Apps SEP-1865](https://img.shields.io/badge/MCP%20Apps-SEP--1865-2563EB.svg?style=flat)](https://github.com/modelcontextprotocol/ext-apps)
[![Node.js >= 20](https://img.shields.io/badge/Node.js-%3E%3D20-339933.svg?style=flat)](https://nodejs.org/)

**Agy Doc Viewer** es un plugin local open-source para **Google Antigravity** con un **MCP App (`SEP-1865`)** integrado que permite visualizar archivos `.pdf`, `.docx`, `.pptx` e imágenes (`.jpg`, `.jpeg`, `.png`, `.webp`, `.svg`) directamente dentro del **panel lateral (`aux_pane`)**, la **vista global** de la barra lateral o **inline en el chat**, y enviar fragmentos seleccionados o referencias de página/diapositiva al agente.

---

## Características principales

- **Integración nativa con las superficies de Antigravity**:
  - Ábrelo desde el botón **`+`** del panel lateral o desde la barra lateral izquierda (`global`) con un lanzador de archivos recientes y selector de ruta.
  - Pide al agente que abra un archivo en el panel lateral (`open_document`) o que muestre una vista rápida inline en el chat (`preview_document_inline`).
  - Incluye regla automática (`rules/AGENTS.md`) y skill (`skills/doc-viewer/SKILL.md`) para que el agente use el visor directamente cuando pides abrir un documento.
- **Visores especializados por formato**:
  - **Imágenes** (`.png`, `.jpg`, `.jpeg`, `.webp`, `.svg`): zoom suave (`+`/`−`/rueda del mouse), paneo arrastrando con clic, ajuste a pantalla y tamaño real `1:1`.
  - **PDF** (`.pdf`): renderizado 100% offline con `pdfjs-dist` empaquetado (sin workers externos, compatible con la CSP estricta `default-src 'none'` de Antigravity), navegación por páginas, atajos de teclado, zoom y capa de texto seleccionable.
  - **DOCX** (`.docx`): vista **Página** tipo Word en solo lectura mediante `docx-preview` (hojas reales con dimensiones, márgenes, interlineado, encabezados, pies de página, tablas e imágenes), más un botón opcional **Lectura** adaptado al tema claro/oscuro con índice lateral de secciones.
  - **PPTX** (`.pptx`): motor híbrido de diapositivas — si detecta LibreOffice (`soffice`) instalado, convierte y cachea el deck a PDF de alta fidelidad; si no, utiliza un visor OOXML nativo en JS/TS sin dependencias externas (`16:9` / `4:3`, texto, formas, tablas e imágenes) con panel de **notas del orador**.
- **Interactividad con el agente (`updateModelContext`)**:
  - Subraya texto en un PDF, DOCX o PPTX y pulsa **Enviar selección** para adjuntar el fragmento junto con el archivo y la página/diapositiva/sección al siguiente mensaje del chat.
  - Pulsa **Adjuntar ref.** en cualquier momento para referenciar la página, diapositiva o imagen actual.
  - Los controles de contexto se ocultan automáticamente en superficies sin conversación (como la vista `global`).
- **Seguridad y archivos grandes**:
  - Las herramientas públicas solo devuelven metadatos ligeros (`< 2 KiB`); los archivos binarios se descargan por bloques de 480 KiB en Base64 mediante herramientas `app`-only (`visibility: ["app"]`), respetando el límite de 1 MiB en `CallToolResult`.
  - Toda la interfaz se empaqueta en un único archivo `dist/ui/index.html` autocontenido, sin llamadas a CDN ni red externa.

---

## Arquitectura

El plugin separa la superficie de visualización, el servidor MCP y el acceso al sistema de archivos en cuatro capas bien delimitadas:

| Capa | Componente | Responsabilidad principal |
| :--- | :--- | :--- |
| **Host** | Antigravity (`aux_pane` / `global` / `inline`) | Invoca herramientas públicas (`open_document`, `preview_document_inline`), carga `ui://agy-doc-viewer/app.html` y sincroniza tema y `updateModelContext` vía `SEP-1865 postMessage`. |
| **Interfaz (UI)** | MCP App autocontenida (`dist/ui/index.html`) | Renderiza PDF, DOCX, PPTX e imágenes en un `iframe` offline sin CDN y solicita datos binarios por bloques mediante herramientas `app`-only (`app_read_document_chunk`, `app_read_docx`, `app_prepare_pptx`). |
| **Servidor MCP** | Node.js + Stdio (`dist/server/index.cjs`) | Devuelve metadatos ligeros (`< 2 KiB`) al modelo, gestiona chunks Base64 de 480 KiB, convierte DOCX/PPTX y mantiene historial de recientes y preferencias. |
| **Seguridad y FS** | `PathValidator` + sanitizadores | Resuelve symlinks (`realpathSync`), restringe rutas a `$HOME` o raíces permitidas, bloquea archivos sensibles y sanitiza HTML/SVG antes de entregarlos a la UI. |

---

## Puesta en marcha

### Requisitos

- **Node.js 20+** y **npm**
- **Google Antigravity**
- *(Opcional)* **LibreOffice (`soffice`)** si deseas renderizado de diapositivas `.pptx` con fidelidad exacta vía PDF cacheado; sin LibreOffice funciona igual con el visor nativo integrado.

### Instalación y ejecución

Clona el repositorio e instala las dependencias:

```bash
git clone https://github.com/tcuenca1/agy-doc-viewer.git
cd agy-doc-viewer
npm install
```

Despliega el plugin compilado en `~/.gemini/config/plugins/agy-doc-viewer/`:

**Windows (PowerShell):**

```powershell
.\scripts\install-local.ps1
```

**macOS / Linux:**

```bash
chmod +x ./scripts/install-local.sh
./scripts/install-local.sh
```

Antigravity detecta automáticamente el plugin en `~/.gemini/config/plugins/agy-doc-viewer/` sin pasos adicionales.

---

## Configuración y modelo de seguridad

Por defecto, `agy-doc-viewer` aplica las siguientes protecciones:

1. **Rutas permitidas**: restringe el acceso al directorio personal del usuario (`$HOME`) resolviendo enlaces simbólicos con `fs.realpathSync`. Puedes limitarlo aún más mediante bandera CLI o variable de entorno:
   - `--allowed-roots="/ruta/uno;/ruta/dos"` (Windows) o `--allowed-roots="/ruta/uno:/ruta/dos"` (macOS/Linux)
   - `AGY_DOC_VIEWER_ALLOWED_ROOTS`
2. **Lista negra de rutas sensibles**: bloquea directorios y archivos sensibles (`.ssh`, `.aws`, `.gnupg`, `.kube`, `.docker`, `.env*`, llaves SSH privadas, `.npmrc`, `.netrc`, `.git-credentials`) incluso dentro de las rutas permitidas.
3. **Filtro estricto de extensiones y tamaño**: solo permite `.pdf`, `.docx`, `.pptx`, `.jpg`, `.jpeg`, `.png`, `.webp` y `.svg` hasta **50 MiB** (configurable con `--max-file-mb` o `AGY_DOC_VIEWER_MAX_FILE_MB`).
4. **Sanitización de contenido**:
   - El HTML del modo lectura de DOCX se sanitiza con lista blanca (`sanitize-html`), eliminando `<script>`, manejadores de eventos e imágenes externas.
   - Los archivos SVG eliminan `<script>`, `<foreignObject>`, atributos `on*` y URIs `javascript:`, renderizándose de forma segura dentro de `<img>`.

---

## Desarrollo y pruebas

```bash
# Verificación de tipos TypeScript (servidor, UI y tests)
npm run typecheck

# Ejecutar tests unitarios e integración MCP
npm test

# Compilar UI autocontenida (dist/ui/index.html) y servidor (dist/server/index.cjs)
npm run build

# Modo watch para iterar rápido sobre la UI
npm run dev:ui
```

> **Consejo para desarrollo rápido de la UI:** define `AGY_DOC_VIEWER_HTML=/ruta/absoluta/a/dist/ui/index.html` en el entorno del servidor MCP mientras corres `npm run dev:ui`. Al reabrir el panel se cargarán los cambios al instante sin reiniciar el servidor.

---

## Estructura del proyecto

```text
agy-doc-viewer/
├── plugin.json                 # Manifiesto oficial del plugin de Antigravity
├── mcp_config.json             # Configuración del servidor MCP (${PLUGIN_ROOT}, ${PLUGIN_DATA})
├── assets/logo.svg             # Icono vectorial de alto contraste
├── skills/doc-viewer/SKILL.md  # Guía para el agente sobre cuándo usar cada herramienta
├── rules/AGENTS.md             # Regla de enrutamiento automático para documentos locales
├── src/
│   ├── shared/                 # Tipos, límites y constantes SEP-1865 compartidas
│   ├── server/                 # Servidor MCP, PathValidator, lector por chunks, DOCX, PPTX y recientes
│   └── ui/                     # UI con @modelcontextprotocol/ext-apps + visores PDF/DOCX/PPTX/Imágenes
├── tests/                      # Tests unitarios y de integración MCP con Vitest
└── scripts/                    # Scripts de instalación local para Windows y macOS/Linux
```

---

## Licencia y autoría

Distribuido bajo licencia **MIT**. Consulta el archivo [LICENSE](./LICENSE) para más detalles.

Desarrollado por **Terry Cuenca** ([@tcuenca1](https://github.com/tcuenca1)).

# Office Preview for Antigravity

Native side-panel previewer for **PowerPoint (`.pptx`)**, **Word (`.docx`)**, and **Excel (`.xlsx`, `.xls`)** files in **Google Antigravity App** (`v2.34.0+`), built as an [MCP App](https://antigravity.google/docs/mcp-apps) plugin.

在 **Google Antigravity App** 右侧面板中直接预览本地 **PPT (`.pptx`)、Word (`.docx`) 和 Excel (`.xlsx`, `.xls`)** 文件的插件，支持超过 10 MiB 的大文件，以及 macOS 原生应用打开与高清 PDF 导出。

## Features / 功能特性

- **Automatic Custom File Viewer (`type: "file"`)**: Clicking any `.pptx`, `.docx`, `.xlsx`, or `.xls` file in Antigravity's file tree, chat links, or **Overview > Documents** automatically opens it in the side panel—without inserting auto-reopening steps into your chat history.
- **PowerPoint (`.pptx`)**: Single-slide & continuous scroll modes, auto-fit & manual zoom, collapsible slide outline, speaker notes drawer, full-deck search, keyboard navigation (`←` / `→` / `Home` / `End`).
- **Word (`.docx`)**: Paginated paper view & continuous flow view, auto-fit width scaling, auto-generated heading outline, in-document search with match highlighting.
- **Excel (`.xlsx`, `.xls`)**: Multi-sheet tabs, sticky headers & row numbers, formula inspection bar (`fx`), merged cell support, row filtering, column sorting, pagination for large sheets, and one-click CSV copy.
- **Large Files (>10 MiB)**: Automatically falls back to chunked local streaming via the companion MCP server when a file exceeds Antigravity's 10 MiB `antigravity-file://` limit, or launch manually from **Overview > Plugins > Office Preview** / the side panel **`+`** menu.
- **macOS Native Actions**: One-click **HD PDF** export (via LibreOffice / Keynote / PowerPoint / Pages / Word / Numbers, opening right inside Antigravity's built-in PDF viewer), **Open in App**, and **Reveal in Finder**.

## Install / 安装方式

Because `dist/` is pre-bundled and Antigravity includes a built-in Node.js runtime, you can install this plugin with a single command (no `npm install` needed):

```bash
git clone https://github.com/Asuka616/agy-office-preview.git ~/.gemini/config/plugins/office-preview
```

Antigravity automatically discovers plugins placed under `~/.gemini/config/plugins/`. Once cloned:
1. Click any `.pptx`, `.docx`, `.xlsx`, or `.xls` file in your workspace, chat links, or **Overview > Documents**.
2. Or open the file picker manually from **Overview > Plugins > Office Preview** or the side panel **`+`** button.

## Update / 更新插件

```bash
cd ~/.gemini/config/plugins/office-preview && git pull
```

Then restart the MCP server in Antigravity: **Plugins > Installed > Office Preview > MCP > ⋮ > Restart**.

## Development / 本地开发与构建

```bash
cd ~/.gemini/config/plugins/office-preview
npm install
npm run build
```

This compiles:
- `dist/server.mjs` — bundled MCP server (`src/server.ts` + `src/macos-helpers.ts`)
- `dist/viewer.html` — single-file HTML/CSS/JS MCP App UI (`src/ui/*`)

## License

[MIT](./LICENSE)

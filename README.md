# Office & Rainbow CSV Preview for Antigravity

All-in-one native side-panel previewer for **PowerPoint (`.pptx`)**, **Word (`.docx`)**, **Excel (`.xlsx`, `.xls`)**, and **Rainbow CSV / TSV (`.csv`, `.tsv`, `.tab`)** files in **Google Antigravity App** (`v2.34.0+`), built purely on the official [MCP Apps](https://antigravity.google/docs/mcp-apps) protocol (zero CDP injection, update-safe).

在 **Google Antigravity App** 右侧面板中直接预览本地 **PPT (`.pptx`)、Word (`.docx`)、Excel (`.xlsx`, `.xls`) 以及彩虹表格 CSV/TSV (`.csv`, `.tsv`, `.tab`)** 文件的一体化官方协议插件，不侵入主界面 DOM，不受 Antigravity 版本更新影响。

## Features / 功能特性

- **Automatic Custom File Viewers (`type: "file"`)**: Clicking any `.pptx`, `.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, or `.tab` file in Antigravity's file tree, chat links, or **Overview > Documents** automatically opens the matching viewer in the side panel—without inserting auto-reopening steps into your chat history.
- **PowerPoint (`.pptx`)**: Single-slide & continuous scroll modes, auto-fit & manual zoom, collapsible slide outline, speaker notes drawer, full-deck search, keyboard navigation (`←` / `→` / `Home` / `End`).
- **Word (`.docx`)**: Paginated paper view & continuous flow view, auto-fit width scaling, auto-generated heading outline, in-document search with match highlighting.
- **Excel (`.xlsx`, `.xls`)**: Multi-sheet tabs, sticky headers & row numbers, formula inspection bar (`fx`), merged cell support, row filtering, column sorting, pagination for large sheets, and one-click CSV copy.
- **Rainbow CSV / TSV (`.csv`, `.tsv`, `.tab`)**:
  - Rainbow column coloring in both **Table View** (sticky header, optional frozen first column, sorting, drag-to-resize columns, column stats tooltip) and **Classic Rainbow Text View** (aligned monospaced columns + column hover indicator), plus **Raw Text View**.
  - Smart numeric precision formatting (`原始` / `.2f` / `.4f` / `%` auto-ratio percentage while keeping Year/ID columns untouched).
  - Global or `column:value` filtering, 200 rows/page pagination, click-to-copy cell values, one-click filtered CSV export, and persistent display preferences.
- **Large Files (>10 MiB)**: Automatically falls back to chunked local streaming via the companion MCP server when a file exceeds Antigravity's 10 MiB `antigravity-file://` limit, or open manually from **Overview > Plugins** / the side panel **`+`** menu (`Office Preview` / `Rainbow CSV Viewer`).
- **macOS Native Actions**: One-click **HD PDF** export for Office files (via LibreOffice / Keynote / PowerPoint / Pages / Word / Numbers, opening right inside Antigravity's built-in PDF viewer), **Open in App**, and **Reveal in Finder**.

## Install / 安装方式

Because `dist/` is pre-bundled and Antigravity includes a built-in Node.js runtime, you can install **both Office Preview and Rainbow CSV Viewer** with a single command (no `npm install` needed):

```bash
git clone https://github.com/Asuka616/agy-office-preview.git ~/.gemini/config/plugins/office-preview
```

Antigravity automatically discovers plugins placed under `~/.gemini/config/plugins/`. Once cloned:
1. Click any `.pptx`, `.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, or `.tab` file in your workspace, chat links, or **Overview > Documents**.
2. Or open either file picker manually from **Overview > Plugins** (`Office Preview` / `Rainbow CSV Viewer`) or the side panel **`+`** button.

## Update / 更新插件

```bash
cd ~/.gemini/config/plugins/office-preview && git pull
```

Then restart the MCP server in Antigravity: **Plugins > Installed > Office & Rainbow CSV Preview > MCP > ⋮ > Restart**.

## Development / 本地开发与构建

```bash
cd ~/.gemini/config/plugins/office-preview
npm install
npm run build
```

This compiles:
- `dist/server.mjs` — unified MCP server (`src/server.ts`, `src/macos-helpers.ts`, `src/csv-helpers.ts`)
- `dist/viewer.html` — single-file Office Preview MCP App UI (`src/ui/*`)
- `dist/csv-viewer.html` — single-file Rainbow CSV Viewer MCP App UI (`src/ui/csv/*`)

## License

[MIT](./LICENSE)

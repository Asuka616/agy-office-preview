import fs from "node:fs";
import fsp from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  registerAppResource,
  registerAppTool,
  RESOURCE_MIME_TYPE,
} from "@modelcontextprotocol/ext-apps/server";
import { z } from "zod/v4";
import {
  convertOfficeToPdf,
  findRecentOfficeFiles,
  locateFilesByName,
  openExternalFile,
  resolveUserPath,
  statOfficeFile,
  SUPPORTED_EXTENSIONS,
} from "./macos-helpers.js";
import {
  findRecentCsvFiles,
  loadPrefsFromDisk,
  locateCsvFilesByName,
  MAX_CHUNK_BYTES as CSV_MAX_CHUNK_BYTES,
  openExternalCsv,
  readCsvChunk,
  sanitizePrefs,
  savePrefsToDisk,
  statCsvFile,
} from "./csv-helpers.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const APP_URI = "ui://office-preview/viewer.html";
const CSV_APP_URI = "ui://office-preview/csv-viewer.html";
const MAX_CHUNK_BYTES = 512 * 1024; // 512 KiB -> ~683 KiB base64, safely under 1 MiB MCP App cap
const MAX_LOCAL_FILE_BYTES = 100 * 1024 * 1024; // 100 MiB safety ceiling

function parseDataDir(): string {
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith("--data-dir=")) {
      const val = arg.slice("--data-dir=".length).trim();
      if (val) return val;
    }
  }
  return path.join(os.tmpdir(), "antigravity-office-preview-data");
}

const DATA_DIR = parseDataDir();

function getViewerHtmlPath(): string {
  if (process.env.OFFICE_PREVIEW_HTML) {
    return process.env.OFFICE_PREVIEW_HTML;
  }
  return path.resolve(__dirname, "viewer.html");
}

function getCsvViewerHtmlPath(): string {
  if (process.env.RAINBOW_CSV_HTML) {
    return process.env.RAINBOW_CSV_HTML;
  }
  return path.resolve(__dirname, "csv-viewer.html");
}

const server = new McpServer(
  {
    name: "office-preview",
    version: "1.2.0",
  },
  {
    capabilities: {
      resources: {},
      tools: {},
    },
  },
);

// 1. Register the single-file HTML MCP App resource
registerAppResource(
  server,
  "Office Preview UI",
  APP_URI,
  {
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const htmlPath = getViewerHtmlPath();
    const html = await fsp.readFile(htmlPath, "utf8");
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  },
);

// 1b. Register the single-file HTML MCP App resource for Rainbow CSV Viewer
registerAppResource(
  server,
  "Rainbow CSV Viewer UI",
  CSV_APP_URI,
  {
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = await fsp.readFile(getCsvViewerHtmlPath(), "utf8");
    return {
      contents: [
        {
          uri: CSV_APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  },
);

// 2. Host-invoked Custom File Viewer (automatically replaces Antigravity's built-in viewer for Office files)
registerAppTool(
  server,
  "view_office_file",
  {
    title: "Office Preview",
    description:
      "Native Antigravity custom file viewer for .pptx, .docx, .xlsx, and .xls files.",
    inputSchema: z.object({
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
    }),
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Office Preview",
            extensions: [".pptx", ".docx", ".xlsx", ".xls"],
          },
        ],
      },
    },
  },
  async (args: { file?: { name: string; resourceUri: string } }) => {
    const file = args.file;
    return {
      content: [
        {
          type: "text",
          text: file
            ? `Opened ${file.name} in Office Preview.`
            : "Office Preview ready.",
        },
      ],
      structuredContent: {
        mode: file ? "file" : "picker",
        file: file ?? null,
      },
    };
  },
);

// 3. Companion side-panel tool (openable from "+" / Overview -> Plugins; handles >10 MiB files!)
// Kept hidden from the model (visibility: ["app"]) so agent turns don't leave auto-opening
// aux_pane steps in the conversation history that re-open on scroll/remount.
registerAppTool(
  server,
  "open_office_preview",
  {
    title: "Office Preview",
    description:
      "Open a local PowerPoint (.pptx), Word (.docx), or Excel (.xlsx, .xls) file in the Antigravity side panel. Supports files larger than 10 MiB and quick export to PDF or opening in native macOS apps.",
    inputSchema: z.object({
      filePath: z
        .string()
        .optional()
        .describe(
          "Optional absolute or ~/ local path to a .pptx, .docx, .xlsx, or .xls file. Omit to open the recent files picker.",
        ),
    }),
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ["app"],
      },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "aux_pane",
            title: "Office Preview",
            hideFloatingComposer: true,
          },
        ],
      },
    },
  },
  async (args: { filePath?: string }) => {
    if (args.filePath && args.filePath.trim()) {
      const info = await statOfficeFile(args.filePath);
      if (!info.exists) {
        return {
          content: [{ type: "text", text: `File not found: ${info.path}` }],
          structuredContent: {
            mode: "error",
            error: `File not found: ${info.path}`,
            filePath: info.path,
          },
        };
      }
      if (!SUPPORTED_EXTENSIONS.has(info.ext)) {
        return {
          content: [
            {
              type: "text",
              text: `Unsupported format "${info.ext}". Supported: .pptx, .docx, .xlsx, .xls`,
            },
          ],
          structuredContent: {
            mode: "error",
            error: `Unsupported format "${info.ext}". Supported: .pptx, .docx, .xlsx, .xls`,
            filePath: info.path,
          },
        };
      }
      return {
        content: [
          {
            type: "text",
            text: `Opened ${info.name} (${(info.size / 1024).toFixed(1)} KiB) in Office Preview.`,
          },
        ],
        structuredContent: {
          mode: "local",
          fileInfo: info,
        },
      };
    }

    const recentFiles = await findRecentOfficeFiles(15);
    return {
      content: [
        {
          type: "text",
          text: `Office Preview opened with ${recentFiles.length} recent Office files.`,
        },
      ],
      structuredContent: {
        mode: "picker",
        recentFiles,
      },
    };
  },
);

// 4. App-only helper: stat local file
registerAppTool(
  server,
  "app_stat_file",
  {
    title: "Stat Office file",
    description: "App-only helper to inspect local Office file metadata.",
    inputSchema: z.object({
      filePath: z.string(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ filePath }: { filePath: string }) => {
    const info = await statOfficeFile(filePath);
    return {
      content: [{ type: "text", text: info.exists ? info.path : "not found" }],
      structuredContent: { ...info },
    };
  },
);

// 5. App-only helper: read local file in chunks (bypasses 10 MiB antigravity-file:// cap)
registerAppTool(
  server,
  "app_read_file_chunk",
  {
    title: "Read Office file chunk",
    description: "App-only helper to stream local Office file bytes in <=512 KiB chunks.",
    inputSchema: z.object({
      filePath: z.string(),
      offset: z.number().int().min(0).default(0),
      length: z.number().int().min(1).max(MAX_CHUNK_BYTES).default(MAX_CHUNK_BYTES),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({
    filePath,
    offset,
    length,
  }: {
    filePath: string;
    offset: number;
    length: number;
  }) => {
    const resolved = resolveUserPath(filePath);
    const info = await statOfficeFile(resolved);
    if (!info.exists) {
      return {
        isError: true,
        content: [{ type: "text", text: `File not found: ${resolved}` }],
      };
    }
    if (!SUPPORTED_EXTENSIONS.has(info.ext)) {
      return {
        isError: true,
        content: [{ type: "text", text: `Unsupported file type: ${info.ext}` }],
      };
    }
    if (info.size > MAX_LOCAL_FILE_BYTES) {
      return {
        isError: true,
        content: [
          {
            type: "text",
            text: `File is too large for in-browser rendering (${(info.size / (1024 * 1024)).toFixed(1)} MiB > 100 MiB). Please open in a native app or convert to PDF.`,
          },
        ],
      };
    }

    const readLen = Math.min(length, MAX_CHUNK_BYTES, Math.max(0, info.size - offset));
    const buf = Buffer.alloc(readLen);
    const fh = await fsp.open(resolved, "r");
    try {
      const { bytesRead } = await fh.read(buf, 0, readLen, offset);
      const slice = bytesRead === readLen ? buf : buf.subarray(0, bytesRead);
      const eof = offset + bytesRead >= info.size;
      return {
        content: [{ type: "text", text: `Read ${bytesRead} bytes` }],
        structuredContent: {
          chunkBase64: slice.toString("base64"),
          offset,
          bytesRead,
          totalSize: info.size,
          eof,
        },
      };
    } finally {
      await fh.close();
    }
  },
);

// 6. App-only helper: locate file on macOS by name (+ optional exact byte size)
registerAppTool(
  server,
  "app_locate_file",
  {
    title: "Locate Office file",
    description: "App-only helper to locate a file path by filename via macOS Spotlight.",
    inputSchema: z.object({
      fileName: z.string(),
      expectedSize: z.number().int().min(0).optional(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ fileName, expectedSize }: { fileName: string; expectedSize?: number }) => {
    const matches = await locateFilesByName(fileName, expectedSize);
    return {
      content: [{ type: "text", text: `Found ${matches.length} match(es)` }],
      structuredContent: { matches },
    };
  },
);

// 7. App-only helper: list recent Office files
registerAppTool(
  server,
  "app_recent_files",
  {
    title: "Recent Office files",
    description: "App-only helper to list recently modified Office files.",
    inputSchema: z.object({}),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async () => {
    const recentFiles = await findRecentOfficeFiles(15);
    return {
      content: [{ type: "text", text: `Found ${recentFiles.length} recent files` }],
      structuredContent: { recentFiles },
    };
  },
);

// 8. App-only helper: open file in native macOS app or Reveal in Finder
registerAppTool(
  server,
  "app_open_external",
  {
    title: "Open in native app",
    description: "App-only helper to open an Office file in a macOS app or Finder.",
    inputSchema: z.object({
      filePath: z.string(),
      appName: z.string().optional(),
      revealInFinder: z.boolean().optional(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({
    filePath,
    appName,
    revealInFinder,
  }: {
    filePath: string;
    appName?: string;
    revealInFinder?: boolean;
  }) => {
    const res = await openExternalFile(filePath, { appName, revealInFinder });
    return {
      isError: !res.ok,
      content: [{ type: "text", text: res.message }],
      structuredContent: { ...res },
    };
  },
);

// 9. App-only helper: convert Office file to high-fidelity PDF
registerAppTool(
  server,
  "app_convert_to_pdf",
  {
    title: "Convert Office file to PDF",
    description: "App-only helper to convert an Office file to PDF for pixel-perfect viewing.",
    inputSchema: z.object({
      filePath: z.string(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ filePath }: { filePath: string }) => {
    const res = await convertOfficeToPdf(filePath);
    return {
      isError: !res.ok,
      content: [
        {
          type: "text",
          text: res.ok
            ? `Converted to PDF via ${res.engine}: ${res.pdfPath}`
            : (res.error ?? "Conversion failed"),
        },
      ],
      structuredContent: { ...res },
    };
  },
);

// 10. Host-invoked Custom File Viewer for CSV/TSV/TAB (Rainbow CSV Viewer)
registerAppTool(
  server,
  "view_csv_file",
  {
    title: "Rainbow CSV Viewer",
    description: "Native Antigravity custom file viewer for .csv, .tsv, and .tab files.",
    inputSchema: z.object({
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
    }),
    _meta: {
      ui: {
        resourceUri: CSV_APP_URI,
      },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Rainbow CSV Viewer",
            extensions: [".csv", ".tsv", ".tab"],
          },
        ],
      },
    },
  },
  async (args: { file?: { name: string; resourceUri: string } }) => {
    const file = args.file;
    const prefs = await loadPrefsFromDisk(DATA_DIR);
    return {
      content: [
        {
          type: "text",
          text: file ? `Opened ${file.name} in Rainbow CSV Viewer.` : "Rainbow CSV Viewer ready.",
        },
      ],
      structuredContent: {
        mode: file ? "file" : "picker",
        file: file ?? null,
        prefs,
      },
    };
  },
);

// 11. Side-panel picker entrypoint for Rainbow CSV Viewer (hidden from model)
registerAppTool(
  server,
  "open_rainbow_csv",
  {
    title: "Rainbow CSV Viewer",
    description:
      "Open a local CSV/TSV file in Rainbow CSV Viewer (accessible from Overview > Plugins or the side panel + menu).",
    inputSchema: z.object({
      filePath: z.string().optional(),
    }),
    _meta: {
      ui: {
        resourceUri: CSV_APP_URI,
        visibility: ["app"],
      },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "aux_pane",
            title: "Rainbow CSV Viewer",
            hideFloatingComposer: true,
          },
        ],
      },
    },
  },
  async (args: { filePath?: string }) => {
    const prefs = await loadPrefsFromDisk(DATA_DIR);
    if (args.filePath && args.filePath.trim()) {
      const info = await statCsvFile(args.filePath);
      if (!info.exists || !info.allowed) {
        return {
          content: [{ type: "text", text: `Cannot open CSV: ${info.error ?? info.path}` }],
          structuredContent: {
            mode: "error",
            error: `Cannot open file (${info.error ?? "not-found"}): ${info.path}`,
            prefs,
          },
        };
      }
      return {
        content: [{ type: "text", text: `Opened ${info.name} in Rainbow CSV Viewer.` }],
        structuredContent: {
          mode: "local",
          fileInfo: info,
          prefs,
        },
      };
    }

    const recentFiles = await findRecentCsvFiles(15);
    return {
      content: [{ type: "text", text: `Rainbow CSV Viewer opened with ${recentFiles.length} recent files.` }],
      structuredContent: {
        mode: "picker",
        recentFiles,
        prefs,
      },
    };
  },
);

// 12. CSV app-only helpers
registerAppTool(
  server,
  "app_stat_csv",
  {
    title: "Stat CSV file",
    description: "App-only helper to inspect local CSV/TSV metadata.",
    inputSchema: z.object({
      filePath: z.string(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ filePath }: { filePath: string }) => {
    const info = await statCsvFile(filePath);
    return {
      content: [{ type: "text", text: info.exists ? info.path : (info.error ?? "not found") }],
      structuredContent: { ...info },
    };
  },
);

registerAppTool(
  server,
  "app_read_csv_chunk",
  {
    title: "Read CSV chunk",
    description: "App-only helper to stream local CSV/TSV file bytes in <=512 KiB chunks.",
    inputSchema: z.object({
      filePath: z.string(),
      offset: z.number().int().min(0).default(0),
      length: z.number().int().min(1).max(CSV_MAX_CHUNK_BYTES).default(CSV_MAX_CHUNK_BYTES),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ filePath, offset, length }: { filePath: string; offset: number; length: number }) => {
    const res = await readCsvChunk(filePath, offset, length);
    if (!res.ok) {
      return {
        isError: true,
        content: [{ type: "text", text: res.error }],
      };
    }
    return {
      content: [{ type: "text", text: `Read ${res.bytesRead} bytes` }],
      structuredContent: { ...res },
    };
  },
);

registerAppTool(
  server,
  "app_locate_csv",
  {
    title: "Locate CSV file",
    description: "App-only helper to locate a CSV/TSV file on disk by filename.",
    inputSchema: z.object({
      fileName: z.string(),
      expectedSize: z.number().int().min(0).optional(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ fileName, expectedSize }: { fileName: string; expectedSize?: number }) => {
    const matches = await locateCsvFilesByName(fileName, expectedSize);
    return {
      content: [{ type: "text", text: `Found ${matches.length} match(es)` }],
      structuredContent: { matches },
    };
  },
);

registerAppTool(
  server,
  "app_recent_csvs",
  {
    title: "Recent CSV files",
    description: "App-only helper to list recently modified CSV/TSV files.",
    inputSchema: z.object({}),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async () => {
    const recentFiles = await findRecentCsvFiles(15);
    return {
      content: [{ type: "text", text: `Found ${recentFiles.length} recent CSV files` }],
      structuredContent: { recentFiles },
    };
  },
);

registerAppTool(
  server,
  "app_open_csv_external",
  {
    title: "Open CSV externally",
    description: "App-only helper to open a CSV/TSV file in default app or Finder.",
    inputSchema: z.object({
      filePath: z.string(),
      revealInFinder: z.boolean().optional(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async ({ filePath, revealInFinder }: { filePath: string; revealInFinder?: boolean }) => {
    const res = await openExternalCsv(filePath, Boolean(revealInFinder));
    return {
      isError: !res.ok,
      content: [{ type: "text", text: res.message }],
      structuredContent: { ...res },
    };
  },
);

registerAppTool(
  server,
  "app_save_csv_prefs",
  {
    title: "Save CSV viewer preferences",
    description: "App-only helper to persist Rainbow CSV Viewer display preferences.",
    inputSchema: z.object({
      mode: z.enum(["table", "rainbow-text", "raw-text"]),
      numMode: z.enum(["raw", "f2", "f4", "pct"]),
      freezeFirst: z.boolean(),
      alignText: z.boolean(),
    }),
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args: {
    mode: "table" | "rainbow-text" | "raw-text";
    numMode: "raw" | "f2" | "f4" | "pct";
    freezeFirst: boolean;
    alignText: boolean;
  }) => {
    const saved = await savePrefsToDisk(DATA_DIR, sanitizePrefs(args));
    return {
      content: [{ type: "text", text: "Preferences saved" }],
      structuredContent: { prefs: saved },
    };
  },
);

async function main() {
  if (!fs.existsSync(getViewerHtmlPath())) {
    console.error(`[office-preview] Warning: viewer HTML not found at ${getViewerHtmlPath()}`);
  }
  if (!fs.existsSync(getCsvViewerHtmlPath())) {
    console.error(`[office-preview] Warning: CSV viewer HTML not found at ${getCsvViewerHtmlPath()}`);
  }
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error("[office-preview] Fatal error:", err);
  process.exit(1);
});

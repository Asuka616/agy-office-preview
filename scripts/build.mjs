import esbuild from "esbuild";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const distDir = path.join(rootDir, "dist");

fs.mkdirSync(distDir, { recursive: true });

// 1. Bundle unified MCP server into dist/server.mjs
await esbuild.build({
  entryPoints: [path.join(rootDir, "src/server.ts")],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "esm",
  outfile: path.join(distDir, "server.mjs"),
  banner: {
    js: `import { createRequire as __createRequire } from "node:module"; const require = __createRequire(import.meta.url);`,
  },
  minify: false,
  sourcemap: false,
});

async function buildSingleFileHtml(entryTs, cssPath, htmlPath, outPath) {
  const uiResult = await esbuild.build({
    entryPoints: [entryTs],
    bundle: true,
    platform: "browser",
    target: ["es2022", "chrome115"],
    format: "iife",
    minify: true,
    write: false,
    define: {
      "process.env.NODE_ENV": '"production"',
      global: "globalThis",
    },
  });

  const jsCode = uiResult.outputFiles[0].text;
  const cssCode = fs.readFileSync(cssPath, "utf8");
  const template = fs.readFileSync(htmlPath, "utf8");

  const safeJs = jsCode.replace(/<\/script>/gi, "<\\/script>");
  const finalHtml = template
    .replace("/*__INLINE_CSS__*/", () => cssCode)
    .replace("/*__INLINE_JS__*/", () => safeJs);

  fs.writeFileSync(outPath, finalHtml, "utf8");
  return fs.statSync(outPath).size;
}

// 2. Bundle Office Preview single-file HTML
const officeHtmlSize = await buildSingleFileHtml(
  path.join(rootDir, "src/ui/main.ts"),
  path.join(rootDir, "src/ui/styles.css"),
  path.join(rootDir, "src/ui/index.html"),
  path.join(distDir, "viewer.html"),
);

// 3. Bundle Rainbow CSV Viewer single-file HTML
const csvHtmlSize = await buildSingleFileHtml(
  path.join(rootDir, "src/ui/csv/main.ts"),
  path.join(rootDir, "src/ui/csv/styles.css"),
  path.join(rootDir, "src/ui/csv/index.html"),
  path.join(distDir, "csv-viewer.html"),
);

const serverSize = fs.statSync(path.join(distDir, "server.mjs")).size;
console.log(
  `Built dist/server.mjs (${(serverSize / 1024).toFixed(1)} KiB), dist/viewer.html (${(officeHtmlSize / (1024 * 1024)).toFixed(2)} MiB), and dist/csv-viewer.html (${(csvHtmlSize / 1024).toFixed(1)} KiB)`,
);
if (officeHtmlSize > 9.5 * 1024 * 1024 || csvHtmlSize > 9.5 * 1024 * 1024) {
  console.warn("WARNING: an HTML bundle is close to Antigravity's 10 MiB resource limit!");
}

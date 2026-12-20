import esbuild from "esbuild";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const distDir = path.join(rootDir, "dist");

fs.mkdirSync(distDir, { recursive: true });

// 1. Bundle MCP server into dist/server.mjs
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

// 2. Bundle UI script into memory
const uiResult = await esbuild.build({
  entryPoints: [path.join(rootDir, "src/ui/main.ts")],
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
const cssCode = fs.readFileSync(path.join(rootDir, "src/ui/styles.css"), "utf8");
const template = fs.readFileSync(path.join(rootDir, "src/ui/index.html"), "utf8");

// Escape </script> inside bundled JS to avoid breaking inline <script> tag
const safeJs = jsCode.replace(/<\/script>/gi, "<\\/script>");
const finalHtml = template
  .replace("/*__INLINE_CSS__*/", () => cssCode)
  .replace("/*__INLINE_JS__*/", () => safeJs);

const outHtmlPath = path.join(distDir, "viewer.html");
fs.writeFileSync(outHtmlPath, finalHtml, "utf8");

const serverSize = fs.statSync(path.join(distDir, "server.mjs")).size;
const htmlSize = fs.statSync(outHtmlPath).size;
console.log(
  `Built dist/server.mjs (${(serverSize / 1024).toFixed(1)} KiB) and dist/viewer.html (${(htmlSize / (1024 * 1024)).toFixed(2)} MiB)`,
);
if (htmlSize > 9.5 * 1024 * 1024) {
  console.warn("WARNING: dist/viewer.html is close to Antigravity's 10 MiB resource limit!");
}

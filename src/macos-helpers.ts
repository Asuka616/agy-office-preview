import { execFile } from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs";
import fsp from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

export const SUPPORTED_EXTENSIONS = new Set([".pptx", ".docx", ".xlsx", ".xls"]);

export interface FileStatInfo {
  exists: boolean;
  path: string;
  name: string;
  ext: string;
  size: number;
  mtimeMs: number;
  apps: string[];
  canConvertPdf: boolean;
}

export interface LocatedFile {
  path: string;
  name: string;
  dir: string;
  size: number;
  mtimeMs: number;
  exactSizeMatch: boolean;
}

const APP_CANDIDATES: Record<string, Array<{ name: string; bundlePath: string }>> = {
  ".pptx": [
    { name: "Microsoft PowerPoint", bundlePath: "/Applications/Microsoft PowerPoint.app" },
    { name: "Keynote", bundlePath: "/Applications/Keynote.app" },
    { name: "WPS Office", bundlePath: "/Applications/wpsoffice.app" },
    { name: "LibreOffice", bundlePath: "/Applications/LibreOffice.app" },
  ],
  ".docx": [
    { name: "Microsoft Word", bundlePath: "/Applications/Microsoft Word.app" },
    { name: "Pages", bundlePath: "/Applications/Pages.app" },
    { name: "WPS Office", bundlePath: "/Applications/wpsoffice.app" },
    { name: "LibreOffice", bundlePath: "/Applications/LibreOffice.app" },
  ],
  ".xlsx": [
    { name: "Microsoft Excel", bundlePath: "/Applications/Microsoft Excel.app" },
    { name: "Numbers", bundlePath: "/Applications/Numbers.app" },
    { name: "WPS Office", bundlePath: "/Applications/wpsoffice.app" },
    { name: "LibreOffice", bundlePath: "/Applications/LibreOffice.app" },
  ],
  ".xls": [
    { name: "Microsoft Excel", bundlePath: "/Applications/Microsoft Excel.app" },
    { name: "Numbers", bundlePath: "/Applications/Numbers.app" },
    { name: "WPS Office", bundlePath: "/Applications/wpsoffice.app" },
    { name: "LibreOffice", bundlePath: "/Applications/LibreOffice.app" },
  ],
};

const ALLOWED_APP_NAMES = new Set<string>(
  Object.values(APP_CANDIDATES)
    .flat()
    .map((a) => a.name),
);

export function resolveUserPath(rawPath: string): string {
  let cleaned = rawPath.trim();
  if (cleaned.startsWith("file://")) {
    try {
      cleaned = decodeURIComponent(new URL(cleaned).pathname);
    } catch {
      cleaned = cleaned.replace(/^file:\/\//, "");
    }
  }
  if (
    (cleaned.startsWith('"') && cleaned.endsWith('"')) ||
    (cleaned.startsWith("'") && cleaned.endsWith("'"))
  ) {
    cleaned = cleaned.slice(1, -1);
  }
  if (cleaned === "~") {
    return os.homedir();
  }
  if (cleaned.startsWith("~/")) {
    return path.join(os.homedir(), cleaned.slice(2));
  }
  return path.resolve(cleaned);
}

export function getInstalledAppsForExt(ext: string): string[] {
  const normalized = ext.toLowerCase();
  const candidates = APP_CANDIDATES[normalized] ?? [];
  return candidates.filter((c) => fs.existsSync(c.bundlePath)).map((c) => c.name);
}

function findSofficePath(): string | null {
  const candidates = [
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/opt/homebrew/bin/soffice",
    "/usr/local/bin/soffice",
  ];
  for (const p of candidates) {
    if (fs.existsSync(p)) return p;
  }
  return null;
}

export function canConvertToPdf(ext: string): boolean {
  if (findSofficePath()) return true;
  if (process.platform !== "darwin") return false;
  const apps = getInstalledAppsForExt(ext);
  return (
    apps.includes("Keynote") ||
    apps.includes("Microsoft PowerPoint") ||
    apps.includes("Pages") ||
    apps.includes("Microsoft Word") ||
    apps.includes("Numbers") ||
    apps.includes("Microsoft Excel")
  );
}

export async function statOfficeFile(rawPath: string): Promise<FileStatInfo> {
  const resolved = resolveUserPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  const name = path.basename(resolved);
  try {
    const st = await fsp.stat(resolved);
    if (!st.isFile()) {
      return {
        exists: false,
        path: resolved,
        name,
        ext,
        size: 0,
        mtimeMs: 0,
        apps: [],
        canConvertPdf: false,
      };
    }
    return {
      exists: true,
      path: resolved,
      name,
      ext,
      size: st.size,
      mtimeMs: st.mtimeMs,
      apps: getInstalledAppsForExt(ext),
      canConvertPdf: canConvertToPdf(ext),
    };
  } catch {
    return {
      exists: false,
      path: resolved,
      name,
      ext,
      size: 0,
      mtimeMs: 0,
      apps: [],
      canConvertPdf: false,
    };
  }
}

function escapeMdfindString(str: string): string {
  return str.replace(/\\/g, "\\\\").replace(/'/g, "\\'");
}

export async function locateFilesByName(
  fileName: string,
  expectedSize?: number,
): Promise<LocatedFile[]> {
  const safeBase = path.basename(fileName.trim());
  if (!safeBase || process.platform !== "darwin") return [];

  try {
    const query = `kMDItemFSName == '${escapeMdfindString(safeBase)}'`;
    const { stdout } = await execFileAsync("/usr/bin/mdfind", [query], {
      timeout: 5000,
      maxBuffer: 2 * 1024 * 1024,
    });
    const lines = stdout
      .split("\n")
      .map((l) => l.trim())
      .filter(Boolean)
      .slice(0, 40);

    const results: LocatedFile[] = [];
    for (const filePath of lines) {
      if (filePath.includes("/.Trash/") || filePath.includes("/Library/Caches/")) {
        continue;
      }
      try {
        const st = await fsp.stat(filePath);
        if (!st.isFile()) continue;
        results.push({
          path: filePath,
          name: path.basename(filePath),
          dir: path.dirname(filePath),
          size: st.size,
          mtimeMs: st.mtimeMs,
          exactSizeMatch:
            typeof expectedSize === "number" && expectedSize > 0 && st.size === expectedSize,
        });
      } catch {
        // Ignore vanished files
      }
    }

    results.sort((a, b) => {
      if (a.exactSizeMatch !== b.exactSizeMatch) return a.exactSizeMatch ? -1 : 1;
      return b.mtimeMs - a.mtimeMs;
    });

    return results.slice(0, 12);
  } catch {
    return [];
  }
}

export async function findRecentOfficeFiles(limit = 15): Promise<LocatedFile[]> {
  if (process.platform !== "darwin") return [];
  const home = os.homedir();
  const query =
    "(kMDItemFSName == '*.pptx'c || kMDItemFSName == '*.docx'c || kMDItemFSName == '*.xlsx'c || kMDItemFSName == '*.xls'c)";

  try {
    const { stdout } = await execFileAsync("/usr/bin/mdfind", ["-onlyin", home, query], {
      timeout: 5000,
      maxBuffer: 4 * 1024 * 1024,
    });
    const candidates = stdout
      .split("\n")
      .map((l) => l.trim())
      .filter(
        (p) =>
          p &&
          !p.includes("/Library/") &&
          !p.includes("/node_modules/") &&
          !p.includes("/.Trash/") &&
          !path.basename(p).startsWith("~$"),
      );

    // Check up to 150 candidates to find the most recently modified
    const sampled = candidates.slice(0, 150);
    const results: LocatedFile[] = [];
    await Promise.all(
      sampled.map(async (filePath) => {
        try {
          const st = await fsp.stat(filePath);
          if (!st.isFile()) return;
          results.push({
            path: filePath,
            name: path.basename(filePath),
            dir: path.dirname(filePath),
            size: st.size,
            mtimeMs: st.mtimeMs,
            exactSizeMatch: false,
          });
        } catch {
          // ignore
        }
      }),
    );

    results.sort((a, b) => b.mtimeMs - a.mtimeMs);
    return results.slice(0, limit);
  } catch {
    return [];
  }
}

export async function openExternalFile(
  rawPath: string,
  options: { appName?: string; revealInFinder?: boolean },
): Promise<{ ok: boolean; message: string }> {
  const resolved = resolveUserPath(rawPath);
  const st = await statOfficeFile(resolved);
  if (!st.exists) {
    return { ok: false, message: `File not found: ${resolved}` };
  }
  if (!SUPPORTED_EXTENSIONS.has(st.ext)) {
    return { ok: false, message: `Unsupported file extension: ${st.ext}` };
  }

  if (process.platform !== "darwin") {
    return { ok: false, message: "External open helper currently supports macOS only." };
  }

  if (options.revealInFinder) {
    await execFileAsync("/usr/bin/open", ["-R", resolved], { timeout: 5000 });
    return { ok: true, message: `Revealed ${st.name} in Finder.` };
  }

  if (options.appName) {
    if (!ALLOWED_APP_NAMES.has(options.appName)) {
      return { ok: false, message: `App not in allowlist: ${options.appName}` };
    }
    const targetApp =
      options.appName === "WPS Office" ? "/Applications/wpsoffice.app" : options.appName;
    await execFileAsync("/usr/bin/open", ["-a", targetApp, resolved], { timeout: 8000 });
    return { ok: true, message: `Opened ${st.name} in ${options.appName}.` };
  }

  await execFileAsync("/usr/bin/open", [resolved], { timeout: 8000 });
  return { ok: true, message: `Opened ${st.name} in default app.` };
}

async function runAppleScript(script: string, args: string[], timeoutMs = 45000): Promise<void> {
  await execFileAsync("/usr/bin/osascript", ["-e", script, ...args], {
    timeout: timeoutMs,
    maxBuffer: 1024 * 1024,
  });
}

export async function convertOfficeToPdf(
  rawPath: string,
): Promise<{ ok: boolean; pdfPath?: string; pdfFileUri?: string; engine?: string; error?: string }> {
  const resolved = resolveUserPath(rawPath);
  const st = await statOfficeFile(resolved);
  if (!st.exists) {
    return { ok: false, error: `File not found: ${resolved}` };
  }
  if (!SUPPORTED_EXTENSIONS.has(st.ext)) {
    return { ok: false, error: `Unsupported extension: ${st.ext}` };
  }

  const cacheDir = path.join(os.tmpdir(), "antigravity-office-preview-pdf");
  await fsp.mkdir(cacheDir, { recursive: true });

  const hash = crypto
    .createHash("sha256")
    .update(`${resolved}|${st.size}|${Math.floor(st.mtimeMs)}`)
    .digest("hex")
    .slice(0, 12);
  const baseSlug = path
    .basename(resolved, st.ext)
    .replace(/[^a-zA-Z0-9._\u4e00-\u9fff-]/g, "_")
    .slice(0, 60);
  const outPdf = path.join(cacheDir, `${baseSlug}-${hash}.pdf`);

  if (fs.existsSync(outPdf)) {
    return {
      ok: true,
      pdfPath: outPdf,
      pdfFileUri: `file://${encodeURI(outPdf)}`,
      engine: "cache",
    };
  }

  // 1. Prefer headless LibreOffice if available (fastest, zero GUI)
  const soffice = findSofficePath();
  if (soffice) {
    try {
      const workDir = path.join(cacheDir, `work-${hash}`);
      await fsp.mkdir(workDir, { recursive: true });
      await execFileAsync(
        soffice,
        ["--headless", "--convert-to", "pdf", "--outdir", workDir, resolved],
        { timeout: 60000 },
      );
      const expected = path.join(workDir, `${path.basename(resolved, st.ext)}.pdf`);
      if (fs.existsSync(expected)) {
        await fsp.rename(expected, outPdf);
        await fsp.rm(workDir, { recursive: true, force: true });
        return {
          ok: true,
          pdfPath: outPdf,
          pdfFileUri: `file://${encodeURI(outPdf)}`,
          engine: "LibreOffice",
        };
      }
    } catch {
      // Fall through to native macOS apps
    }
  }

  if (process.platform !== "darwin") {
    return {
      ok: false,
      error: "Install LibreOffice (soffice) to enable high-fidelity PDF conversion.",
    };
  }

  const apps = getInstalledAppsForExt(st.ext);
  const errors: string[] = [];

  // 2. macOS iWork apps (Keynote / Pages / Numbers) — clean, native PDF export
  const iWorkMap: Record<string, string> = {
    ".pptx": "Keynote",
    ".docx": "Pages",
    ".xlsx": "Numbers",
    ".xls": "Numbers",
  };
  const iWorkApp = iWorkMap[st.ext];
  if (iWorkApp && apps.includes(iWorkApp)) {
    const script = `
on run argv
  set inPath to item 1 of argv
  set outPath to item 2 of argv
  set inFile to POSIX file inPath
  set outFile to POSIX file outPath
  tell application "${iWorkApp}"
    set wasRunning to running
    set doc to open inFile
    export doc to outFile as PDF
    close doc saving no
    if not wasRunning then quit
  end tell
end run
`;
    try {
      await runAppleScript(script, [resolved, outPdf], 60000);
      if (fs.existsSync(outPdf)) {
        return {
          ok: true,
          pdfPath: outPdf,
          pdfFileUri: `file://${encodeURI(outPdf)}`,
          engine: iWorkApp,
        };
      }
    } catch (err) {
      errors.push(`${iWorkApp}: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  // 3. Microsoft Office fallback (PowerPoint / Word / Excel)
  if (st.ext === ".pptx" && apps.includes("Microsoft PowerPoint")) {
    const script = `
on run argv
  set inPath to item 1 of argv
  set outPath to item 2 of argv
  set inFile to POSIX file inPath
  set outFile to POSIX file outPath
  tell application "Microsoft PowerPoint"
    open inFile
    save active presentation in outFile as save as PDF
    close active presentation saving no
  end tell
end run
`;
    try {
      await runAppleScript(script, [resolved, outPdf], 60000);
      if (fs.existsSync(outPdf)) {
        return {
          ok: true,
          pdfPath: outPdf,
          pdfFileUri: `file://${encodeURI(outPdf)}`,
          engine: "Microsoft PowerPoint",
        };
      }
    } catch (err) {
      errors.push(`PowerPoint: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  if (st.ext === ".docx" && apps.includes("Microsoft Word")) {
    const script = `
on run argv
  set inPath to item 1 of argv
  set outPath to item 2 of argv
  set inFile to POSIX file inPath
  set outFile to POSIX file outPath
  tell application "Microsoft Word"
    open inFile
    save as active document file name (outFile as text) file format format PDF
    close active document saving no
  end tell
end run
`;
    try {
      await runAppleScript(script, [resolved, outPdf], 60000);
      if (fs.existsSync(outPdf)) {
        return {
          ok: true,
          pdfPath: outPdf,
          pdfFileUri: `file://${encodeURI(outPdf)}`,
          engine: "Microsoft Word",
        };
      }
    } catch (err) {
      errors.push(`Word: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  return {
    ok: false,
    error:
      errors.length > 0
        ? `PDF export failed (${errors.join(" | ")}). You may need to allow Automation permission in macOS System Settings > Privacy & Security > Automation, or click "Open in App" directly.`
        : "No supported PDF conversion engine found.",
  };
}

import { execFile } from "node:child_process";
import fs from "node:fs";
import fsp from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

export const ALLOWED_EXTS = new Set([".csv", ".tsv", ".tab"]);
export const MAX_PREVIEW_BYTES = 16 * 1024 * 1024; // 16 MiB cap for local streaming preview
export const MAX_CHUNK_BYTES = 512 * 1024; // 512 KiB chunks -> safely under 1 MiB MCP cap

const SENSITIVE_SEGMENTS = new Set([".ssh", ".aws", ".gnupg", ".kube", ".npmrc", ".netrc"]);

export interface CsvStatInfo {
  exists: boolean;
  allowed: boolean;
  error?: string;
  path: string;
  name: string;
  ext: string;
  size: number;
  mtimeMs: number;
}

export interface LocatedCsvFile {
  path: string;
  name: string;
  dir: string;
  size: number;
  mtimeMs: number;
  exactSizeMatch: boolean;
}

export interface UserPrefs {
  mode: "table" | "rainbow-text" | "raw-text";
  numMode: "raw" | "f2" | "f4" | "pct";
  freezeFirst: boolean;
  alignText: boolean;
}

export const DEFAULT_PREFS: UserPrefs = {
  mode: "table",
  numMode: "raw",
  freezeFirst: true,
  alignText: true,
};

export function resolveUserPath(rawPath: string): string {
  let cleaned = String(rawPath || "").trim();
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
  if (cleaned === "~") return os.homedir();
  if (cleaned.startsWith("~/")) return path.join(os.homedir(), cleaned.slice(2));
  return path.resolve(cleaned);
}

export function validateCsvPath(rawPath: string): { ok: true; resolved: string } | { ok: false; error: string } {
  if (typeof rawPath !== "string") return { ok: false, error: "invalid-path" };
  const resolvedInput = resolveUserPath(rawPath);
  if (!resolvedInput || resolvedInput.includes("\0")) {
    return { ok: false, error: "invalid-path" };
  }

  const ext = path.extname(resolvedInput).toLowerCase();
  if (!ALLOWED_EXTS.has(ext)) {
    return { ok: false, error: `unsupported-extension (${ext || "none"})` };
  }

  let resolved: string;
  try {
    resolved = fs.realpathSync(resolvedInput);
  } catch {
    return { ok: false, error: "not-found" };
  }

  const realExt = path.extname(resolved).toLowerCase();
  if (!ALLOWED_EXTS.has(realExt)) {
    return { ok: false, error: `unsupported-extension (${realExt || "none"})` };
  }

  const segments = resolved.split(/[\\/]+/).filter(Boolean).map((s) => s.toLowerCase());
  for (const seg of segments) {
    if (SENSITIVE_SEGMENTS.has(seg)) {
      return { ok: false, error: "forbidden-path" };
    }
  }

  const blockedPrefix = path.join(os.homedir(), "Library", "Keychains").toLowerCase();
  if (resolved.toLowerCase().startsWith(blockedPrefix)) {
    return { ok: false, error: "forbidden-path" };
  }

  return { ok: true, resolved };
}

export async function statCsvFile(rawPath: string): Promise<CsvStatInfo> {
  const cleaned = resolveUserPath(rawPath);
  const name = path.basename(cleaned);
  const ext = path.extname(cleaned).toLowerCase();

  const check = validateCsvPath(cleaned);
  if (!check.ok) {
    return {
      exists: false,
      allowed: false,
      error: check.error,
      path: cleaned,
      name,
      ext,
      size: 0,
      mtimeMs: 0,
    };
  }

  try {
    const st = await fsp.stat(check.resolved);
    if (!st.isFile()) {
      return {
        exists: false,
        allowed: false,
        error: "not-a-file",
        path: check.resolved,
        name: path.basename(check.resolved),
        ext: path.extname(check.resolved).toLowerCase(),
        size: 0,
        mtimeMs: 0,
      };
    }
    return {
      exists: true,
      allowed: true,
      path: check.resolved,
      name: path.basename(check.resolved),
      ext: path.extname(check.resolved).toLowerCase(),
      size: st.size,
      mtimeMs: st.mtimeMs,
    };
  } catch {
    return {
      exists: false,
      allowed: false,
      error: "stat-failed",
      path: check.resolved,
      name: path.basename(check.resolved),
      ext: path.extname(check.resolved).toLowerCase(),
      size: 0,
      mtimeMs: 0,
    };
  }
}

export async function readCsvChunk(
  rawPath: string,
  offset: number,
  length: number,
): Promise<
  | {
      ok: true;
      chunkBase64: string;
      offset: number;
      bytesRead: number;
      totalSize: number;
      effectiveLimit: number;
      truncated: boolean;
      eof: boolean;
    }
  | { ok: false; error: string }
> {
  const info = await statCsvFile(rawPath);
  if (!info.exists || !info.allowed) {
    return { ok: false, error: info.error ?? "not-found" };
  }

  const effectiveLimit = Math.min(info.size, MAX_PREVIEW_BYTES);
  const truncated = info.size > MAX_PREVIEW_BYTES;
  const safeOffset = Math.max(0, Math.min(offset, effectiveLimit));
  const readLen = Math.min(length, MAX_CHUNK_BYTES, Math.max(0, effectiveLimit - safeOffset));

  const buf = Buffer.alloc(readLen);
  const fh = await fsp.open(info.path, "r");
  try {
    const { bytesRead } = await fh.read(buf, 0, readLen, safeOffset);
    const slice = bytesRead === readLen ? buf : buf.subarray(0, bytesRead);
    const eof = safeOffset + bytesRead >= effectiveLimit;
    return {
      ok: true,
      chunkBase64: slice.toString("base64"),
      offset: safeOffset,
      bytesRead,
      totalSize: info.size,
      effectiveLimit,
      truncated,
      eof,
    };
  } finally {
    await fh.close();
  }
}

function escapeMdfindString(str: string): string {
  return str.replace(/\\/g, "\\\\").replace(/'/g, "\\'");
}

export async function locateCsvFilesByName(
  fileName: string,
  expectedSize?: number,
): Promise<LocatedCsvFile[]> {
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

    const results: LocatedCsvFile[] = [];
    for (const filePath of lines) {
      if (filePath.includes("/.Trash/") || filePath.includes("/Library/Caches/")) continue;
      const check = validateCsvPath(filePath);
      if (!check.ok) continue;
      try {
        const st = await fsp.stat(check.resolved);
        if (!st.isFile()) continue;
        results.push({
          path: check.resolved,
          name: path.basename(check.resolved),
          dir: path.dirname(check.resolved),
          size: st.size,
          mtimeMs: st.mtimeMs,
          exactSizeMatch:
            typeof expectedSize === "number" && expectedSize > 0 && st.size === expectedSize,
        });
      } catch {
        // ignore vanished file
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

export async function findRecentCsvFiles(limit = 15): Promise<LocatedCsvFile[]> {
  if (process.platform !== "darwin") return [];
  const home = os.homedir();
  const query = "(kMDItemFSName == '*.csv'c || kMDItemFSName == '*.tsv'c || kMDItemFSName == '*.tab'c)";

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
          !p.includes("/.git/"),
      )
      .slice(0, 150);

    const results: LocatedCsvFile[] = [];
    await Promise.all(
      candidates.map(async (filePath) => {
        const check = validateCsvPath(filePath);
        if (!check.ok) return;
        try {
          const st = await fsp.stat(check.resolved);
          if (!st.isFile()) return;
          results.push({
            path: check.resolved,
            name: path.basename(check.resolved),
            dir: path.dirname(check.resolved),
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

export async function openExternalCsv(
  rawPath: string,
  revealInFinder = false,
): Promise<{ ok: boolean; message: string }> {
  const info = await statCsvFile(rawPath);
  if (!info.exists || !info.allowed) {
    return { ok: false, message: `Cannot open file: ${info.error ?? info.path}` };
  }
  if (process.platform !== "darwin") {
    return { ok: false, message: "External open helper currently supports macOS only." };
  }
  if (revealInFinder) {
    await execFileAsync("/usr/bin/open", ["-R", info.path], { timeout: 5000 });
    return { ok: true, message: `已在访达中显示 ${info.name}` };
  }
  await execFileAsync("/usr/bin/open", [info.path], { timeout: 8000 });
  return { ok: true, message: `已使用系统默认应用打开 ${info.name}` };
}

export function sanitizePrefs(raw: unknown): UserPrefs {
  const p = (raw && typeof raw === "object" ? raw : {}) as Partial<UserPrefs>;
  return {
    mode:
      p.mode === "table" || p.mode === "rainbow-text" || p.mode === "raw-text"
        ? p.mode
        : DEFAULT_PREFS.mode,
    numMode:
      p.numMode === "raw" || p.numMode === "f2" || p.numMode === "f4" || p.numMode === "pct"
        ? p.numMode
        : DEFAULT_PREFS.numMode,
    freezeFirst: typeof p.freezeFirst === "boolean" ? p.freezeFirst : DEFAULT_PREFS.freezeFirst,
    alignText: typeof p.alignText === "boolean" ? p.alignText : DEFAULT_PREFS.alignText,
  };
}

export async function loadPrefsFromDisk(dataDir: string): Promise<UserPrefs> {
  try {
    const raw = await fsp.readFile(path.join(dataDir, "prefs.json"), "utf8");
    return sanitizePrefs(JSON.parse(raw));
  } catch {
    return { ...DEFAULT_PREFS };
  }
}

export async function savePrefsToDisk(dataDir: string, prefs: UserPrefs): Promise<UserPrefs> {
  const clean = sanitizePrefs(prefs);
  try {
    await fsp.mkdir(dataDir, { recursive: true });
    await fsp.writeFile(path.join(dataDir, "prefs.json"), JSON.stringify(clean, null, 2) + "\n", "utf8");
  } catch {
    // Non-fatal if storage directory is unwritable
  }
  return clean;
}

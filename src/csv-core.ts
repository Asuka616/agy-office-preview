export interface RainbowColor {
  fg: string;
  bg: string;
  headBg: string;
  border: string;
}

export interface ParsedCsv {
  delimiter: string;
  headers: string[];
  rows: string[][];
}

export interface ColumnMeta {
  index: number;
  name: string;
  isNumeric: boolean;
  isIntegerCol: boolean;
  isYearLike: boolean;
  isIdLike: boolean;
  isRateLike: boolean;
  nonEmpty: number;
  nullCount: number;
  min: number | null;
  max: number | null;
  mean: number | null;
  suggestedWidthCh: number;
}

export interface IndexedRow {
  origIdx: number;
  cells: string[];
}

export type NumMode = "raw" | "f2" | "f4" | "pct";
export type ViewMode = "table" | "rainbow-text" | "raw-text";

export const RAINBOW_LIGHT: RainbowColor[] = [
  { fg: "#1D4ED8", bg: "rgba(37, 99, 235, 0.055)", headBg: "rgba(37, 99, 235, 0.12)", border: "rgba(37, 99, 235, 0.25)" },
  { fg: "#047857", bg: "rgba(5, 150, 105, 0.055)", headBg: "rgba(5, 150, 105, 0.12)", border: "rgba(5, 150, 105, 0.25)" },
  { fg: "#7C3AED", bg: "rgba(124, 58, 237, 0.055)", headBg: "rgba(124, 58, 237, 0.12)", border: "rgba(124, 58, 237, 0.25)" },
  { fg: "#C2410C", bg: "rgba(234, 88, 12, 0.055)", headBg: "rgba(234, 88, 12, 0.12)", border: "rgba(234, 88, 12, 0.25)" },
  { fg: "#BE123C", bg: "rgba(225, 29, 72, 0.055)", headBg: "rgba(225, 29, 72, 0.12)", border: "rgba(225, 29, 72, 0.25)" },
  { fg: "#0F766E", bg: "rgba(13, 148, 136, 0.055)", headBg: "rgba(13, 148, 136, 0.12)", border: "rgba(13, 148, 136, 0.25)" },
  { fg: "#A16207", bg: "rgba(202, 138, 4, 0.06)", headBg: "rgba(202, 138, 4, 0.13)", border: "rgba(202, 138, 4, 0.25)" },
  { fg: "#4338CA", bg: "rgba(79, 70, 229, 0.055)", headBg: "rgba(79, 70, 229, 0.12)", border: "rgba(79, 70, 229, 0.25)" },
  { fg: "#A21CAF", bg: "rgba(192, 38, 211, 0.055)", headBg: "rgba(192, 38, 211, 0.12)", border: "rgba(192, 38, 211, 0.25)" },
  { fg: "#0369A1", bg: "rgba(2, 132, 199, 0.055)", headBg: "rgba(2, 132, 199, 0.12)", border: "rgba(2, 132, 199, 0.25)" },
];

export const RAINBOW_DARK: RainbowColor[] = [
  { fg: "#60A5FA", bg: "rgba(96, 165, 250, 0.075)", headBg: "rgba(96, 165, 250, 0.16)", border: "rgba(96, 165, 250, 0.30)" },
  { fg: "#34D399", bg: "rgba(52, 211, 153, 0.075)", headBg: "rgba(52, 211, 153, 0.16)", border: "rgba(52, 211, 153, 0.30)" },
  { fg: "#C084FC", bg: "rgba(192, 132, 252, 0.075)", headBg: "rgba(192, 132, 252, 0.16)", border: "rgba(192, 132, 252, 0.30)" },
  { fg: "#FB923C", bg: "rgba(251, 146, 60, 0.075)", headBg: "rgba(251, 146, 60, 0.16)", border: "rgba(251, 146, 60, 0.30)" },
  { fg: "#FB7185", bg: "rgba(251, 113, 133, 0.075)", headBg: "rgba(251, 113, 133, 0.16)", border: "rgba(251, 113, 133, 0.30)" },
  { fg: "#2DD4BF", bg: "rgba(45, 212, 191, 0.075)", headBg: "rgba(45, 212, 191, 0.16)", border: "rgba(45, 212, 191, 0.30)" },
  { fg: "#FACC15", bg: "rgba(250, 204, 21, 0.075)", headBg: "rgba(250, 204, 21, 0.16)", border: "rgba(250, 204, 21, 0.30)" },
  { fg: "#818CF8", bg: "rgba(129, 140, 248, 0.075)", headBg: "rgba(129, 140, 248, 0.16)", border: "rgba(129, 140, 248, 0.30)" },
  { fg: "#F472B6", bg: "rgba(244, 114, 182, 0.075)", headBg: "rgba(244, 114, 182, 0.16)", border: "rgba(244, 114, 182, 0.30)" },
  { fg: "#38BDF8", bg: "rgba(56, 189, 248, 0.075)", headBg: "rgba(56, 189, 248, 0.16)", border: "rgba(56, 189, 248, 0.30)" },
];

export function getPalette(isDark: boolean): RainbowColor[] {
  return isDark ? RAINBOW_DARK : RAINBOW_LIGHT;
}

export function detectDelimiter(sampleText: string, extHint?: string): string {
  const ext = String(extHint || "").toLowerCase().replace(/^\./, "");
  if (ext === "tsv" || ext === "tab") return "\t";
  const lines = String(sampleText || "")
    .replace(/^\uFEFF/, "")
    .split(/\r?\n/)
    .filter((l) => l.trim().length > 0)
    .slice(0, 12);
  if (lines.length === 0) return ",";
  const candidates = [",", "\t", ";", "|"];
  let bestDelim = ",";
  let bestScore = -1;
  for (const d of candidates) {
    const counts = lines.map((line) => {
      let c = 0;
      let inQuotes = false;
      for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (ch === '"') {
          inQuotes = !inQuotes;
        } else if (!inQuotes && ch === d) {
          c += 1;
        }
      }
      return c;
    });
    const nonZero = counts.filter((n) => n > 0);
    if (nonZero.length === 0) continue;
    const avg = nonZero.reduce((a, b) => a + b, 0) / counts.length;
    const variance = counts.reduce((acc, n) => acc + Math.pow(n - avg, 2), 0) / counts.length;
    const consistency = 1 / (1 + variance);
    const score = avg * consistency + (d === "," ? 0.05 : 0);
    if (score > bestScore) {
      bestScore = score;
      bestDelim = d;
    }
  }
  return bestDelim;
}

export function parseDelimitedText(
  text: string,
  opts: { delimiter?: string; extHint?: string; maxRows?: number } = {},
): ParsedCsv {
  const raw = String(text || "").replace(/^\uFEFF/, "");
  if (!raw.trim()) {
    return { delimiter: ",", headers: [], rows: [] };
  }
  const delimiter = opts.delimiter || detectDelimiter(raw.slice(0, 8192), opts.extHint);
  const maxRows =
    typeof opts.maxRows === "number" && Number.isInteger(opts.maxRows) && opts.maxRows > 0
      ? opts.maxRows
      : Infinity;

  const allRows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;
  let i = 0;
  const len = raw.length;

  while (i < len) {
    const ch = raw[i];
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < len && raw[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i += 1;
        continue;
      }
      field += ch;
      i += 1;
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
      i += 1;
      continue;
    }
    if (ch === delimiter) {
      row.push(field);
      field = "";
      i += 1;
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      row.push(field);
      field = "";
      if (ch === "\r" && i + 1 < len && raw[i + 1] === "\n") {
        i += 2;
      } else {
        i += 1;
      }
      if (row.length > 1 || (row.length === 1 && row[0] !== "")) {
        allRows.push(row);
        if (allRows.length > maxRows) break;
      }
      row = [];
      continue;
    }
    field += ch;
    i += 1;
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    if (row.length > 1 || (row.length === 1 && row[0] !== "")) {
      allRows.push(row);
    }
  }

  if (allRows.length === 0) {
    return { delimiter, headers: [], rows: [] };
  }

  const headers = allRows[0].map((h, idx) => (h !== "" ? h : `col_${idx + 1}`));
  let maxCols = headers.length;
  const rows = allRows.slice(1);
  for (let r = 0; r < rows.length; r++) {
    if (rows[r].length > maxCols) maxCols = rows[r].length;
  }
  while (headers.length < maxCols) {
    headers.push(`col_${headers.length + 1}`);
  }

  return { delimiter, headers, rows };
}

const YEAR_OR_ID_NAME_RE =
  /(?:^|[_\-\s])(year|yr|id|code|zip|month|day|date|vintage|period|quarter|ticker|isin|cusip)(?:$|[_\-\s])/i;
const RATE_NAME_RE =
  /(?:^|[_\-\s])(rate|ratio|pct|percent|prob|probability|share|yield|return|ret|margin|vol|volatility|drawdown|dd|default|resolution|weight|wt|alpha|beta|irr|apr|roi|roe|roa|ctr|cvr|auc)(?:$|[_\-\s])/i;

export function parseStrictNumber(raw: unknown): number {
  if (raw === null || raw === undefined) return NaN;
  const s = String(raw).trim();
  if (!s) return NaN;
  if (/^(?:nan|null|none|na|n\/a|-|inf|-inf|infinity)$/i.test(s)) return NaN;
  const cleaned = s.replace(/,/g, "");
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(cleaned)) return NaN;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : NaN;
}

export function analyzeColumns(
  headers: string[],
  rows: string[][],
  sampleLimit = 1000,
): ColumnMeta[] {
  const colCount = headers.length;
  const totalRows = rows.length;
  const step = totalRows > sampleLimit ? Math.max(1, Math.floor(totalRows / sampleLimit)) : 1;
  const meta: ColumnMeta[] = [];

  for (let c = 0; c < colCount; c++) {
    const name = String(headers[c] || "");
    let nonEmpty = 0;
    let numericCount = 0;
    let intCount = 0;
    let unitIntervalCount = 0;
    let hasDecimal = false;
    let min = Infinity;
    let max = -Infinity;
    let sum = 0;
    let maxTextLen = name.length;

    for (let r = 0; r < totalRows; r += step) {
      const raw = rows[r][c] ?? "";
      const s = String(raw).trim();
      if (s.length > maxTextLen) maxTextLen = Math.min(s.length, 48);
      if (!s) continue;
      nonEmpty += 1;
      const n = parseStrictNumber(s);
      if (Number.isFinite(n)) {
        numericCount += 1;
        if (Number.isInteger(n) && !s.includes(".")) {
          intCount += 1;
        } else {
          hasDecimal = true;
        }
        if (n >= -1 && n <= 1) {
          unitIntervalCount += 1;
        }
        if (n < min) min = n;
        if (n > max) max = n;
        sum += n;
      }
    }

    const isNumeric = nonEmpty > 0 && numericCount / nonEmpty >= 0.8;
    const isIntegerCol = isNumeric && !hasDecimal && intCount === numericCount;
    const isYearLike =
      isIntegerCol && min >= 1900 && max <= 2100 && YEAR_OR_ID_NAME_RE.test(name);
    const isIdLike = isIntegerCol && YEAR_OR_ID_NAME_RE.test(name);
    const isRateLike =
      isNumeric &&
      !isIntegerCol &&
      (RATE_NAME_RE.test(name) ||
        (unitIntervalCount / Math.max(1, numericCount) >= 0.85 && min >= -1 && max <= 1.000001));

    meta.push({
      index: c,
      name,
      isNumeric,
      isIntegerCol,
      isYearLike,
      isIdLike,
      isRateLike,
      nonEmpty,
      nullCount: Math.max(0, Math.ceil(totalRows / step) - nonEmpty),
      min: isNumeric ? min : null,
      max: isNumeric ? max : null,
      mean: isNumeric && numericCount > 0 ? sum / numericCount : null,
      suggestedWidthCh: Math.max(8, Math.min(34, maxTextLen + 3)),
    });
  }
  return meta;
}

function formatNumberWithCommas(num: number, decimals: number): string {
  const fixed = decimals >= 0 ? num.toFixed(decimals) : String(num);
  const parts = fixed.split(".");
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return parts.length > 1 ? `${parts[0]}.${parts[1]}` : parts[0];
}

export function formatCellValue(
  rawVal: unknown,
  colMeta: ColumnMeta | undefined,
  numMode: NumMode,
): string {
  const raw = rawVal === null || rawVal === undefined ? "" : String(rawVal);
  if (!numMode || numMode === "raw" || !colMeta || !colMeta.isNumeric) {
    return raw;
  }
  const trimmed = raw.trim();
  if (!trimmed) return raw;
  const n = parseStrictNumber(trimmed);
  if (!Number.isFinite(n)) return raw;

  if (colMeta.isYearLike || colMeta.isIdLike) {
    return trimmed;
  }
  if (colMeta.isIntegerCol) {
    return formatNumberWithCommas(n, 0);
  }
  if (numMode === "pct") {
    if (colMeta.isRateLike) {
      return `${(n * 100).toFixed(2)}%`;
    }
    return formatNumberWithCommas(n, 4);
  }
  if (numMode === "f2") {
    return formatNumberWithCommas(n, 2);
  }
  if (numMode === "f4") {
    return formatNumberWithCommas(n, 4);
  }
  return raw;
}

export function filterAndSortRows(
  rows: string[][],
  headers: string[],
  query: string,
  sortCol: number,
  sortDir: -1 | 0 | 1,
): IndexedRow[] {
  const q = String(query || "").trim().toLowerCase();
  let colFilterIdx = -1;
  let colFilterTerm = "";
  if (q.includes(":")) {
    const sepIdx = q.indexOf(":");
    const colKey = q.slice(0, sepIdx).trim();
    const term = q.slice(sepIdx + 1).trim();
    if (colKey && term) {
      const found = headers.findIndex(
        (h) => String(h).toLowerCase() === colKey || String(h).toLowerCase().includes(colKey),
      );
      if (found >= 0) {
        colFilterIdx = found;
        colFilterTerm = term;
      }
    }
  }

  const indexed: IndexedRow[] = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!q) {
      indexed.push({ origIdx: i + 1, cells: r });
    } else if (colFilterIdx >= 0) {
      if (String(r[colFilterIdx] ?? "").toLowerCase().includes(colFilterTerm)) {
        indexed.push({ origIdx: i + 1, cells: r });
      }
    } else {
      let hit = false;
      for (let c = 0; c < r.length; c++) {
        if (String(r[c] ?? "").toLowerCase().includes(q)) {
          hit = true;
          break;
        }
      }
      if (hit) indexed.push({ origIdx: i + 1, cells: r });
    }
  }

  if (sortCol >= 0 && (sortDir === 1 || sortDir === -1)) {
    indexed.sort((a, b) => {
      const va = a.cells[sortCol] ?? "";
      const vb = b.cells[sortCol] ?? "";
      const na = parseStrictNumber(va);
      const nb = parseStrictNumber(vb);
      if (Number.isFinite(na) && Number.isFinite(nb)) {
        return (na - nb) * sortDir;
      }
      if (Number.isFinite(na) && !Number.isFinite(nb)) return -1 * sortDir;
      if (!Number.isFinite(na) && Number.isFinite(nb)) return 1 * sortDir;
      return String(va).localeCompare(String(vb)) * sortDir;
    });
  }

  return indexed;
}

export function formatStatSummary(colMeta: ColumnMeta | undefined): string {
  if (!colMeta) return "";
  const parts = [`#${colMeta.index + 1} ${colMeta.name}`];
  if (colMeta.isNumeric) {
    parts.push(colMeta.isIntegerCol ? "整数列" : colMeta.isRateLike ? "比率/浮点列" : "数值列");
    parts.push(`非空 ${colMeta.nonEmpty}`);
    if (colMeta.min !== null) parts.push(`Min ${Number(colMeta.min.toPrecision(6))}`);
    if (colMeta.max !== null) parts.push(`Max ${Number(colMeta.max.toPrecision(6))}`);
    if (colMeta.mean !== null) parts.push(`Mean ${Number(colMeta.mean.toPrecision(6))}`);
  } else {
    parts.push(`文本列 · 非空 ${colMeta.nonEmpty}`);
  }
  return parts.join(" | ");
}

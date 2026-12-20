import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import {
  analyzeColumns,
  filterAndSortRows,
  formatCellValue,
  formatStatSummary,
  getPalette,
  parseDelimitedText,
  type ColumnMeta,
  type IndexedRow,
  type NumMode,
  type ParsedCsv,
  type RainbowColor,
  type ViewMode,
} from "../../csv-core.js";

interface FileRef {
  name: string;
  resourceUri: string;
}

interface CsvStatInfo {
  exists: boolean;
  allowed: boolean;
  error?: string;
  path: string;
  name: string;
  ext: string;
  size: number;
  mtimeMs: number;
}

interface LocatedCsvFile {
  path: string;
  name: string;
  dir: string;
  size: number;
  mtimeMs: number;
  exactSizeMatch?: boolean;
}

interface UserPrefs {
  mode: ViewMode;
  numMode: NumMode;
  freezeFirst: boolean;
  alignText: boolean;
}

const PAGE_SIZE = 200;

const toolbar = document.getElementById("toolbar") as HTMLElement;
const toolbarRow2 = document.getElementById("toolbar-row2") as HTMLElement;
const modeSeg = document.getElementById("mode-seg") as HTMLElement;
const numSeg = document.getElementById("num-seg") as HTMLElement;
const btnFreeze = document.getElementById("btn-freeze") as HTMLButtonElement;
const btnAlign = document.getElementById("btn-align") as HTMLButtonElement;
const btnCopyCsv = document.getElementById("btn-copy-csv") as HTMLButtonElement;
const btnOpenExt = document.getElementById("btn-open-ext") as HTMLButtonElement;
const btnFinder = document.getElementById("btn-finder") as HTMLButtonElement;
const searchInput = document.getElementById("search-input") as HTMLInputElement;
const hoverBadge = document.getElementById("hover-badge") as HTMLElement;
const countPill = document.getElementById("count-pill") as HTMLElement;
const btnPrev = document.getElementById("btn-prev") as HTMLButtonElement;
const pagePill = document.getElementById("page-pill") as HTMLElement;
const btnNext = document.getElementById("btn-next") as HTMLButtonElement;
const stage = document.getElementById("stage") as HTMLElement;
const toastEl = document.getElementById("toast") as HTMLElement;

const app = new App({ name: "Rainbow CSV Viewer", version: "1.2.0" }, {});

let isDark = false;
let prefs: UserPrefs = {
  mode: "table",
  numMode: "raw",
  freezeFirst: true,
  alignText: true,
};

let currentLoadKey = "";
let currentFileName = "";
let currentFileSize = 0;
let currentLocalPath: string | null = null;
let rawText = "";
let truncated = false;
let parsed: ParsedCsv = { delimiter: ",", headers: [], rows: [] };
let colMeta: ColumnMeta[] = [];
let query = "";
let sortCol = -1;
let sortDir: -1 | 0 | 1 = 0;
let page = 0;
const colWidths = new Map<number, number>();
let toastTimer: number | undefined;

function getExt(name: string): string {
  const idx = name.lastIndexOf(".");
  return idx >= 0 ? name.slice(idx).toLowerCase() : "";
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MiB`;
}

function showToast(msg: string) {
  toastEl.textContent = msg;
  toastEl.setAttribute("data-show", "1");
  window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => {
    toastEl.removeAttribute("data-show");
  }, 1800);
}

function copyText(val: string, label?: string) {
  const text = String(val ?? "");
  const done = () => {
    if (label) {
      showToast(label);
    } else {
      showToast(`已复制: ${text.length > 48 ? text.slice(0, 48) + "…" : text}`);
    }
  };
  if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
    navigator.clipboard
      .writeText(text)
      .then(done)
      .catch(() => {
        fallbackCopy(text);
        done();
      });
  } else {
    fallbackCopy(text);
    done();
  }
}

function fallbackCopy(val: string) {
  const ta = document.createElement("textarea");
  ta.value = val;
  ta.style.position = "fixed";
  ta.style.opacity = "0";
  document.body.appendChild(ta);
  ta.select();
  try {
    document.execCommand("copy");
  } catch {
    // ignore
  }
  ta.remove();
}

function decodeBase64ToUtf8(b64: string): string {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new TextDecoder("utf-8").decode(bytes);
}

function decodeBase64ToBytes(b64: string): Uint8Array {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function persistPrefs() {
  void app
    .callServerTool({
      name: "app_save_csv_prefs",
      arguments: { ...prefs },
    })
    .catch(() => {
      // Non-fatal
    });
}

function applyIncomingPrefs(next?: Partial<UserPrefs>) {
  if (!next || typeof next !== "object") return;
  if (next.mode === "table" || next.mode === "rainbow-text" || next.mode === "raw-text") {
    prefs.mode = next.mode;
  }
  if (next.numMode === "raw" || next.numMode === "f2" || next.numMode === "f4" || next.numMode === "pct") {
    prefs.numMode = next.numMode;
  }
  if (typeof next.freezeFirst === "boolean") prefs.freezeFirst = next.freezeFirst;
  if (typeof next.alignText === "boolean") prefs.alignText = next.alignText;
}

function showLoading(title: string, sub = "") {
  toolbar.classList.add("hidden");
  stage.innerHTML = "";
  const wrap = document.createElement("div");
  wrap.className = "rcsv-center";
  const spinner = document.createElement("div");
  spinner.className = "rcsv-spinner";
  const t = document.createElement("div");
  t.className = "rcsv-state-title";
  t.textContent = title;
  wrap.append(spinner, t);
  if (sub) {
    const s = document.createElement("div");
    s.className = "rcsv-state-sub";
    s.textContent = sub;
    wrap.append(s);
  }
  stage.append(wrap);
}

function showError(title: string, detail: string) {
  toolbar.classList.add("hidden");
  stage.innerHTML = "";
  const wrap = document.createElement("div");
  wrap.className = "rcsv-center";
  const t = document.createElement("div");
  t.className = "rcsv-state-title";
  t.textContent = title;
  const s = document.createElement("div");
  s.className = "rcsv-state-sub";
  s.textContent = detail;
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "rcsv-btn rcsv-btn-outline";
  btn.textContent = "浏览最近 CSV 文件";
  btn.onclick = () => void openRecentPicker();
  wrap.append(t, s, btn);
  stage.append(wrap);
}

function syncToolbar() {
  toolbar.classList.remove("hidden");
  modeSeg.querySelectorAll<HTMLButtonElement>("button[data-mode]").forEach((b) => {
    b.setAttribute("data-active", b.dataset.mode === prefs.mode ? "1" : "0");
  });
  numSeg.querySelectorAll<HTMLButtonElement>("button[data-num]").forEach((b) => {
    b.setAttribute("data-active", b.dataset.num === prefs.numMode ? "1" : "0");
  });
  numSeg.classList.toggle("hidden", prefs.mode !== "table");
  btnFreeze.classList.toggle("hidden", prefs.mode !== "table");
  btnAlign.classList.toggle("hidden", prefs.mode !== "rainbow-text");
  toolbarRow2.classList.toggle("hidden", prefs.mode === "raw-text");
  if (prefs.mode !== "rainbow-text") hoverBadge.classList.add("hidden");

  btnFreeze.setAttribute("data-active", prefs.freezeFirst ? "1" : "0");
  btnAlign.setAttribute("data-active", prefs.alignText ? "1" : "0");
}

function renderStage() {
  syncToolbar();

  if (prefs.mode === "raw-text") {
    const pre = document.createElement("pre");
    pre.className = "rcsv-raw-pre";
    pre.textContent = rawText || "(空文件)";
    stage.replaceChildren(pre);
    return;
  }

  const { headers, rows, delimiter } = parsed;
  const palette = getPalette(isDark);

  if (!headers.length) {
    stage.innerHTML = '<div class="rcsv-center"><div class="rcsv-state-sub">当前文件暂无可解析的表格数据</div></div>';
    countPill.textContent = "0 行 · 0 列";
    pagePill.textContent = "1 / 1";
    btnPrev.disabled = true;
    btnNext.disabled = true;
    return;
  }

  const filtered = filterAndSortRows(rows, headers, query, sortCol, sortDir);
  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  if (page >= totalPages) page = totalPages - 1;
  if (page < 0) page = 0;

  const truncNote = truncated ? "+" : "";
  countPill.textContent = query.trim()
    ? `${filtered.length} / ${rows.length}${truncNote} 行 · ${headers.length} 列`
    : `${rows.length}${truncNote} 行 · ${headers.length} 列`;
  pagePill.textContent = `${page + 1} / ${totalPages}`;
  btnPrev.disabled = page <= 0;
  btnNext.disabled = page >= totalPages - 1;

  const pageSlice = filtered.slice(page * PAGE_SIZE, (page + 1) * PAGE_SIZE);
  if (prefs.mode === "table") {
    renderTableView(headers, pageSlice, palette);
  } else {
    renderRainbowTextView(headers, pageSlice, delimiter, palette);
  }
}

function renderTableView(headers: string[], pageSlice: IndexedRow[], palette: RainbowColor[]) {
  const table = document.createElement("table");
  table.className = "rcsv-table" + (prefs.freezeFirst ? " rcsv-freeze-1" : "");

  const thead = document.createElement("thead");
  const headTr = document.createElement("tr");

  const idxTh = document.createElement("th");
  idxTh.className = "rcsv-idx-col";
  idxTh.textContent = "#";
  headTr.appendChild(idxTh);

  headers.forEach((h, c) => {
    const meta = colMeta[c];
    const color = palette[c % palette.length];
    const th = document.createElement("th");
    th.className = `rcsv-col-${c}` + (meta?.isNumeric ? " rcsv-th-num" : "");
    th.style.setProperty("--col-fg", color.fg);
    th.style.setProperty("--col-head-bg", color.headBg);
    th.style.setProperty("--col-border", color.border);
    th.title = formatStatSummary(meta) + "\n点击列头排序 · 拖动右边距调节列宽";

    const savedWidth = colWidths.get(c);
    if (savedWidth) {
      th.style.width = `${savedWidth}px`;
      th.style.minWidth = `${savedWidth}px`;
      th.style.maxWidth = `${savedWidth}px`;
    }

    const inner = document.createElement("div");
    inner.className = "rcsv-th-inner";
    const label = document.createElement("span");
    label.textContent = h;
    inner.appendChild(label);

    if (sortCol === c && sortDir !== 0) {
      const arrow = document.createElement("span");
      arrow.className = "rcsv-sort-badge";
      arrow.textContent = sortDir === 1 ? "▲" : "▼";
      inner.appendChild(arrow);
    }
    th.appendChild(inner);

    th.addEventListener("click", (ev) => {
      if ((ev.target as HTMLElement)?.classList?.contains("rcsv-resizer")) return;
      if (sortCol !== c) {
        sortCol = c;
        sortDir = 1;
      } else if (sortDir === 1) {
        sortDir = -1;
      } else {
        sortCol = -1;
        sortDir = 0;
      }
      page = 0;
      renderStage();
    });

    const resizer = document.createElement("div");
    resizer.className = "rcsv-resizer";
    resizer.addEventListener("dblclick", (ev) => {
      ev.stopPropagation();
      colWidths.delete(c);
      renderStage();
    });
    resizer.addEventListener("mousedown", (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      const startX = ev.clientX;
      const startW = th.getBoundingClientRect().width;
      const onMove = (moveEv: MouseEvent) => {
        const nextW = Math.max(56, Math.min(560, Math.round(startW + (moveEv.clientX - startX))));
        colWidths.set(c, nextW);
        th.style.width = `${nextW}px`;
        th.style.minWidth = `${nextW}px`;
        th.style.maxWidth = `${nextW}px`;
      };
      const onUp = () => {
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
      };
      window.addEventListener("mousemove", onMove);
      window.addEventListener("mouseup", onUp);
    });
    th.appendChild(resizer);
    headTr.appendChild(th);
  });
  thead.appendChild(headTr);

  const tbody = document.createElement("tbody");
  const frag = document.createDocumentFragment();
  for (const item of pageSlice) {
    const tr = document.createElement("tr");
    const idxTd = document.createElement("td");
    idxTd.className = "rcsv-idx-col";
    idxTd.textContent = String(item.origIdx);
    tr.appendChild(idxTd);

    for (let c = 0; c < headers.length; c++) {
      const meta = colMeta[c];
      const color = palette[c % palette.length];
      const rawVal = item.cells[c] ?? "";
      const formatted = formatCellValue(rawVal, meta, prefs.numMode);
      const td = document.createElement("td");
      td.className = `rcsv-col-${c}` + (meta?.isNumeric ? " rcsv-td-num" : "");
      td.style.setProperty("--col-fg", color.fg);
      td.style.setProperty("--col-bg", color.bg);
      td.textContent = formatted;
      if (formatted !== rawVal) {
        td.title = `${headers[c]} · 原始值: ${rawVal}（点击复制）`;
      } else if (String(rawVal).length > 24) {
        td.title = `${headers[c]}: ${rawVal}（点击复制）`;
      } else {
        td.title = `${headers[c]}（点击复制）`;
      }
      td.addEventListener("click", () => copyText(rawVal));
      tr.appendChild(td);
    }
    frag.appendChild(tr);
  }
  tbody.appendChild(frag);
  table.append(thead, tbody);
  stage.replaceChildren(table);
}

function renderRainbowTextView(
  headers: string[],
  pageSlice: IndexedRow[],
  delimiter: string,
  palette: RainbowColor[],
) {
  const wrap = document.createElement("div");
  wrap.className = "rcsv-rtext";
  const sepDisplay = delimiter === "\t" ? " ⇥ " : `${delimiter} `;

  const widths = headers.map((h) => String(h).length);
  if (prefs.alignText) {
    for (const item of pageSlice) {
      for (let c = 0; c < headers.length; c++) {
        const len = String(item.cells[c] ?? "").length;
        if (len > widths[c]) widths[c] = Math.min(len, 40);
      }
    }
  }

  const showColHover = (c: number) => {
    const color = palette[c % palette.length];
    hoverBadge.classList.remove("hidden");
    hoverBadge.textContent = `列 #${c + 1} · ${headers[c]}`;
    hoverBadge.style.color = color.fg;
    hoverBadge.style.background = color.headBg;
    hoverBadge.style.borderColor = color.border;
  };

  function buildLine(lineNum: number, cells: string[], isHeader: boolean) {
    const line = document.createElement("div");
    line.className = "rcsv-rline" + (isHeader ? " rcsv-rline-head" : "");
    const gutter = document.createElement("span");
    gutter.className = "rcsv-rln";
    gutter.textContent = String(lineNum);
    line.appendChild(gutter);

    for (let c = 0; c < headers.length; c++) {
      const color = palette[c % palette.length];
      const val = String(cells[c] ?? "");
      const tok = document.createElement("span");
      tok.className = "rcsv-rtok";
      tok.style.color = color.fg;
      tok.textContent = prefs.alignText && c < headers.length - 1 ? val.padEnd(widths[c], " ") : val;
      tok.title = `列 #${c + 1} ${headers[c]}（点击复制）`;
      tok.addEventListener("mouseenter", () => showColHover(c));
      tok.addEventListener("click", () => copyText(val));
      line.appendChild(tok);

      if (c < headers.length - 1) {
        const sep = document.createElement("span");
        sep.className = "rcsv-rsep";
        sep.textContent = sepDisplay;
        line.appendChild(sep);
      }
    }
    return line;
  }

  const frag = document.createDocumentFragment();
  frag.appendChild(buildLine(1, headers, true));
  for (const item of pageSlice) {
    frag.appendChild(buildLine(item.origIdx + 1, item.cells, false));
  }
  wrap.appendChild(frag);
  stage.replaceChildren(wrap);
}

function loadCsvText(name: string, text: string, opts: { isTruncated?: boolean; size?: number } = {}) {
  currentFileName = name;
  currentFileSize = opts.size ?? text.length;
  rawText = text;
  truncated = Boolean(opts.isTruncated);
  colWidths.clear();
  sortCol = -1;
  sortDir = 0;
  query = "";
  searchInput.value = "";
  page = 0;
  parsed = parseDelimitedText(text, { extHint: getExt(name) });
  colMeta = analyzeColumns(parsed.headers, parsed.rows);
  renderStage();
}

async function loadLocalCsv(
  filePath: string,
  knownInfo?: CsvStatInfo,
  options: { skipIfSame?: boolean } = {},
) {
  let info = knownInfo;
  if (!info) {
    showLoading("正在读取 CSV 文件…", filePath);
    const statRes = await app.callServerTool({
      name: "app_stat_csv",
      arguments: { filePath },
    });
    info = statRes.structuredContent as unknown as CsvStatInfo;
  }
  if (!info || !info.exists || !info.allowed) {
    currentLoadKey = "";
    showError("无法打开文件", info?.error ?? filePath);
    return;
  }

  const key = `local:${info.path}:${info.mtimeMs}:${info.size}`;
  if (options.skipIfSame && currentLoadKey === key && parsed.headers.length > 0) {
    return;
  }
  currentLoadKey = key;
  currentLocalPath = info.path;

  const chunks: Uint8Array[] = [];
  let offset = 0;
  let totalRead = 0;
  let isTruncated = false;

  try {
    while (true) {
      showLoading(
        `正在加载 ${info.name}…`,
        `${formatBytes(totalRead)} / ${formatBytes(info.size)}`,
      );
      const res = await app.callServerTool({
        name: "app_read_csv_chunk",
        arguments: {
          filePath: info.path,
          offset,
          length: 512 * 1024,
        },
      });
      if (res.isError) {
        const msg = (res.content?.[0] as { text?: string } | undefined)?.text ?? "读取失败";
        throw new Error(msg);
      }
      const data = res.structuredContent as {
        chunkBase64: string;
        bytesRead: number;
        truncated: boolean;
        eof: boolean;
      };
      const bytes = decodeBase64ToBytes(data.chunkBase64);
      chunks.push(bytes);
      totalRead += data.bytesRead;
      offset += data.bytesRead;
      isTruncated = Boolean(data.truncated);
      if (data.eof || data.bytesRead === 0) break;
    }

    const merged = new Uint8Array(totalRead);
    let pos = 0;
    for (const c of chunks) {
      merged.set(c, pos);
      pos += c.length;
    }
    let text = new TextDecoder("utf-8").decode(merged);
    if (isTruncated) {
      const lastNl = text.lastIndexOf("\n");
      if (lastNl > 0) text = text.slice(0, lastNl + 1);
      showToast(`大文件已截断预览前 ${formatBytes(totalRead)}（共 ${formatBytes(info.size)}）`);
    }
    loadCsvText(info.name, text, { isTruncated, size: info.size });
  } catch (err) {
    showError(`加载 ${info.name} 失败`, err instanceof Error ? err.message : String(err));
  }
}

async function loadAntigravityFile(file: FileRef) {
  const key = `resource:${file.resourceUri}`;
  if (currentLoadKey === key) return;
  currentLoadKey = key;
  currentLocalPath = null;
  currentFileName = file.name;
  showLoading(`正在加载 ${file.name}…`);

  try {
    const res = await app.readServerResource({ uri: file.resourceUri });
    const item = res.contents?.[0];
    if (!item) throw new Error("宿主返回了空文件资源");
    let text = "";
    let size = 0;
    if ("text" in item && typeof item.text === "string") {
      text = item.text;
      size = text.length;
    } else if ("blob" in item && typeof item.blob === "string") {
      text = decodeBase64ToUtf8(item.blob);
      size = Math.floor((item.blob.length * 3) / 4);
    } else {
      throw new Error("不支持的资源格式");
    }
    loadCsvText(file.name, text, { isTruncated: false, size });
  } catch (err) {
    // Fallback for >10 MiB files via Spotlight locate + chunked local read
    try {
      const locRes = await app.callServerTool({
        name: "app_locate_csv",
        arguments: { fileName: file.name },
      });
      const matches = ((locRes.structuredContent as { matches?: LocatedCsvFile[] })?.matches) ?? [];
      if (matches.length >= 1) {
        await loadLocalCsv(matches[0].path);
        return;
      }
    } catch {
      // fall through
    }
    showError(
      `无法加载 ${file.name}`,
      err instanceof Error ? err.message : String(err),
    );
  }
}

async function openRecentPicker(initialFiles?: LocatedCsvFile[]) {
  toolbar.classList.add("hidden");
  currentLoadKey = "picker";
  currentLocalPath = null;

  let files = initialFiles;
  if (!files) {
    showLoading("正在扫描最近的 CSV/TSV 文件…");
    try {
      const res = await app.callServerTool({ name: "app_recent_csvs", arguments: {} });
      files = ((res.structuredContent as { recentFiles?: LocatedCsvFile[] })?.recentFiles) ?? [];
    } catch {
      files = [];
    }
  }

  stage.innerHTML = "";
  const shell = document.createElement("div");
  shell.className = "rcsv-picker";

  const hero = document.createElement("div");
  hero.innerHTML = `
    <h2>🌈 Rainbow CSV Viewer</h2>
    <p>点击 Antigravity 中任意 <code>.csv</code> / <code>.tsv</code> / <code>.tab</code> 文件即可自动在侧边栏以彩虹表格打开，或在下方选择本地文件。</p>
  `;

  const form = document.createElement("form");
  form.className = "rcsv-path-form";
  const input = document.createElement("input");
  input.className = "rcsv-path-input";
  input.placeholder = "粘贴本地路径（例如 ~/Desktop/data.csv）…";
  const submit = document.createElement("button");
  submit.type = "submit";
  submit.className = "rcsv-btn rcsv-btn-outline";
  submit.setAttribute("data-active", "1");
  submit.textContent = "打开";
  form.append(input, submit);
  form.onsubmit = (e) => {
    e.preventDefault();
    const val = input.value.trim();
    if (val) void loadLocalCsv(val);
  };

  const drop = document.createElement("div");
  drop.className = "rcsv-drop";
  drop.textContent = "或者直接把 .csv / .tsv 文件拖放到这里预览";
  drop.addEventListener("dragover", (e) => {
    e.preventDefault();
    drop.classList.add("drag-over");
  });
  drop.addEventListener("dragleave", () => drop.classList.remove("drag-over"));
  drop.addEventListener("drop", async (e) => {
    e.preventDefault();
    drop.classList.remove("drag-over");
    const f = e.dataTransfer?.files?.[0];
    if (!f) return;
    const text = await f.text();
    currentLoadKey = `drop:${f.name}:${f.size}`;
    currentLocalPath = null;
    loadCsvText(f.name, text, { isTruncated: false, size: f.size });
  });

  const list = document.createElement("div");
  list.className = "rcsv-recent-list";
  if (!files || files.length === 0) {
    list.innerHTML = '<div class="rcsv-state-sub">未找到最近的 CSV/TSV 文件</div>';
  } else {
    for (const f of files) {
      const row = document.createElement("button");
      row.type = "button";
      row.className = "rcsv-recent-row";
      row.innerHTML = `
        <div class="rcsv-recent-info">
          <div class="rcsv-recent-name"></div>
          <div class="rcsv-recent-dir"></div>
        </div>
        <span class="rcsv-recent-size">${formatBytes(f.size)}</span>
      `;
      (row.querySelector(".rcsv-recent-name") as HTMLElement).textContent = f.name;
      (row.querySelector(".rcsv-recent-dir") as HTMLElement).textContent = f.dir;
      row.onclick = () => void loadLocalCsv(f.path);
      list.appendChild(row);
    }
  }

  shell.append(hero, form, drop, list);
  stage.appendChild(shell);
}

async function resolveLocalPathForExternal(revealInFinder: boolean) {
  let targetPath = currentLocalPath;
  if (!targetPath && currentFileName) {
    const res = await app.callServerTool({
      name: "app_locate_csv",
      arguments: {
        fileName: currentFileName,
        expectedSize: currentFileSize > 0 ? currentFileSize : undefined,
      },
    });
    const matches = ((res.structuredContent as { matches?: LocatedCsvFile[] })?.matches) ?? [];
    if (matches.length > 0) {
      targetPath = matches[0].path;
      currentLocalPath = targetPath;
    }
  }
  if (!targetPath) {
    showToast("无法定位当前文件的本地路径");
    return;
  }
  const res = await app.callServerTool({
    name: "app_open_csv_external",
    arguments: { filePath: targetPath, revealInFinder },
  });
  const data = res.structuredContent as { message?: string };
  showToast(data?.message ?? "已完成");
}

function escapeCsvCell(v: string, delim: string): string {
  const s = String(v ?? "");
  if (s.includes(delim) || s.includes('"') || s.includes("\n") || s.includes("\r")) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

// ==================== UI EVENT WIRING ====================

modeSeg.addEventListener("click", (ev) => {
  const btn = (ev.target as HTMLElement)?.closest<HTMLButtonElement>("button[data-mode]");
  if (!btn) return;
  const next = btn.dataset.mode as ViewMode;
  if (next === prefs.mode) return;
  prefs.mode = next;
  persistPrefs();
  renderStage();
});

numSeg.addEventListener("click", (ev) => {
  const btn = (ev.target as HTMLElement)?.closest<HTMLButtonElement>("button[data-num]");
  if (!btn) return;
  const next = btn.dataset.num as NumMode;
  if (next === prefs.numMode) return;
  prefs.numMode = next;
  persistPrefs();
  renderStage();
});

btnFreeze.addEventListener("click", () => {
  prefs.freezeFirst = !prefs.freezeFirst;
  persistPrefs();
  renderStage();
});

btnAlign.addEventListener("click", () => {
  prefs.alignText = !prefs.alignText;
  persistPrefs();
  renderStage();
});

btnCopyCsv.addEventListener("click", () => {
  const { headers, rows, delimiter } = parsed;
  if (!headers.length) {
    copyText(rawText, "已复制原文");
    return;
  }
  const filtered = filterAndSortRows(rows, headers, query, sortCol, sortDir);
  const lines = [
    headers.map((h) => escapeCsvCell(h, delimiter)).join(delimiter),
    ...filtered.map((item) =>
      headers.map((_, c) => escapeCsvCell(item.cells[c] ?? "", delimiter)).join(delimiter),
    ),
  ];
  copyText(lines.join("\n"), `已复制 ${filtered.length} 行 CSV`);
});

btnOpenExt.addEventListener("click", () => void resolveLocalPathForExternal(false));
btnFinder.addEventListener("click", () => void resolveLocalPathForExternal(true));

let searchTimer: number | undefined;
searchInput.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => {
    query = searchInput.value;
    page = 0;
    renderStage();
  }, 120);
});

btnPrev.addEventListener("click", () => {
  if (page > 0) {
    page -= 1;
    renderStage();
    stage.scrollTop = 0;
  }
});

btnNext.addEventListener("click", () => {
  page += 1;
  renderStage();
  stage.scrollTop = 0;
});

// ==================== MCP APP BOOTSTRAP ====================

function applyHostContext(ctx: ReturnType<App["getHostContext"]>) {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    const nextDark = ctx.theme === "dark";
    if (nextDark !== isDark) {
      isDark = nextDark;
      if (parsed.headers.length > 0) renderStage();
    }
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

app.onhostcontextchanged = (ctx) => {
  applyHostContext(ctx as ReturnType<App["getHostContext"]>);
};

app.ontoolinput = ({ arguments: args }) => {
  const input = (args ?? {}) as { file?: FileRef; filePath?: string };
  if (input.file?.resourceUri) {
    void loadAntigravityFile(input.file);
  } else if (input.filePath) {
    showLoading("正在打开文件…", input.filePath);
  }
};

app.ontoolresult = (result) => {
  const data = (result.structuredContent ?? {}) as {
    mode?: string;
    file?: FileRef | null;
    fileInfo?: CsvStatInfo;
    recentFiles?: LocatedCsvFile[];
    prefs?: Partial<UserPrefs>;
    error?: string;
  };
  applyIncomingPrefs(data.prefs);

  if (data.mode === "file" && data.file?.resourceUri) {
    void loadAntigravityFile(data.file);
  } else if (data.mode === "local" && data.fileInfo) {
    void loadLocalCsv(data.fileInfo.path, data.fileInfo, { skipIfSame: true });
  } else if (data.mode === "error") {
    showError("无法打开文件", data.error ?? "未知错误");
  } else if (data.mode === "picker") {
    void openRecentPicker(data.recentFiles);
  }
};

async function bootstrap() {
  try {
    await app.connect();
    applyHostContext(app.getHostContext());
  } catch (err) {
    showError(
      "MCP App 连接失败",
      err instanceof Error ? err.message : String(err),
    );
  }
}

void bootstrap();

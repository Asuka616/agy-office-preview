import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import { z } from "zod/v4";
import { renderDocxViewer } from "./docx-viewer.js";
import { renderExcelViewer } from "./excel-viewer.js";
import { renderPptxViewer, type ViewerHandle } from "./pptx-viewer.js";

const ToggleAuxPaneResultSchema = z
  .object({
    isError: z.boolean().optional(),
  })
  .passthrough();

interface FileRef {
  name: string;
  resourceUri: string;
}

interface FileStatInfo {
  exists: boolean;
  path: string;
  name: string;
  ext: string;
  size: number;
  mtimeMs: number;
  apps: string[];
  canConvertPdf: boolean;
}

interface LocatedFile {
  path: string;
  name: string;
  dir: string;
  size: number;
  mtimeMs: number;
  exactSizeMatch?: boolean;
}

const extBadge = document.getElementById("ext-badge") as HTMLElement;
const fileTitle = document.getElementById("file-title") as HTMLElement;
const fileMeta = document.getElementById("file-meta") as HTMLElement;
const viewerControls = document.getElementById("viewer-controls") as HTMLElement;
const nativeActions = document.getElementById("native-actions") as HTMLElement;
const btnPdf = document.getElementById("btn-pdf") as HTMLButtonElement;
const btnOpenMenu = document.getElementById("btn-open-menu") as HTMLButtonElement;
const openMenu = document.getElementById("open-menu") as HTMLElement;
const toastBar = document.getElementById("toast-bar") as HTMLElement;
const viewerBody = document.getElementById("viewer-body") as HTMLElement;
const locateModal = document.getElementById("locate-modal") as HTMLElement;
const modalTitle = document.getElementById("modal-title") as HTMLElement;
const modalBody = document.getElementById("modal-body") as HTMLElement;
const modalClose = document.getElementById("modal-close") as HTMLButtonElement;

const app = new App({ name: "Office Preview", version: "1.1.0" }, {});

let activeViewer: ViewerHandle | null = null;
let currentLoadKey = "";
let currentFileName = "";
let currentFileExt = "";
let currentFileSize = 0;
let currentLocalPath: string | null = null;
let currentApps: string[] = [];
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

function showToast(message: string, isError = false, durationMs = 4200) {
  window.clearTimeout(toastTimer);
  toastBar.textContent = message;
  toastBar.classList.toggle("error", isError);
  toastBar.classList.remove("hidden");
  if (durationMs > 0) {
    toastTimer = window.setTimeout(() => {
      toastBar.classList.add("hidden");
    }, durationMs);
  }
}

function hideToast() {
  window.clearTimeout(toastTimer);
  toastBar.classList.add("hidden");
}

function showLoading(title: string, subtitle = "", progressPct?: number) {
  viewerBody.innerHTML = "";
  const wrap = document.createElement("div");
  wrap.className = "center-state";

  const spinner = document.createElement("div");
  spinner.className = "spinner";
  const t = document.createElement("div");
  t.className = "state-title";
  t.textContent = title;
  wrap.append(spinner, t);

  if (subtitle) {
    const sub = document.createElement("div");
    sub.className = "state-sub";
    sub.textContent = subtitle;
    wrap.append(sub);
  }

  if (typeof progressPct === "number") {
    const track = document.createElement("div");
    track.className = "progress-track";
    const fill = document.createElement("div");
    fill.className = "progress-fill";
    fill.style.width = `${Math.min(100, Math.max(0, progressPct))}%`;
    track.append(fill);
    wrap.append(track);
  }

  viewerBody.append(wrap);
}

function setHeader(name: string, ext: string, size?: number) {
  currentFileName = name;
  currentFileExt = ext.toLowerCase();
  currentFileSize = size ?? 0;

  const badgeKey = currentFileExt.replace(/^\./, "");
  extBadge.textContent = badgeKey.toUpperCase() || "OFFICE";
  extBadge.className = `ext-badge ${badgeKey}`;
  fileTitle.textContent = name;
  fileTitle.title = currentLocalPath ?? name;
  fileMeta.textContent = size && size > 0 ? formatBytes(size) : "";
  nativeActions.classList.remove("hidden");
  rebuildOpenMenu();
}

function decodeBase64ToBytes(b64: string): Uint8Array<ArrayBuffer> {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(new ArrayBuffer(len));
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function renderBuffer(name: string, buffer: ArrayBuffer) {
  activeViewer?.destroy();
  activeViewer = null;

  const ext = getExt(name);
  setHeader(name, ext, buffer.byteLength);
  showLoading(`Rendering ${name}…`);

  try {
    if (ext === ".pptx") {
      activeViewer = await renderPptxViewer(buffer, viewerControls, viewerBody);
    } else if (ext === ".docx") {
      activeViewer = await renderDocxViewer(buffer, viewerControls, viewerBody);
    } else if (ext === ".xlsx" || ext === ".xls") {
      activeViewer = await renderExcelViewer(buffer, viewerControls, viewerBody);
    } else {
      throw new Error(`Unsupported file extension: ${ext || "(none)"}`);
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    renderErrorState(
      `Could not render ${name}`,
      msg,
      true,
    );
  }
}

function renderErrorState(title: string, detail: string, allowLocateFallback = false) {
  viewerControls.innerHTML = "";
  viewerBody.innerHTML = "";
  const wrap = document.createElement("div");
  wrap.className = "center-state";

  const h = document.createElement("div");
  h.className = "state-title";
  h.textContent = title;

  const p = document.createElement("div");
  p.className = "state-sub";
  p.textContent = detail;

  wrap.append(h, p);

  const actions = document.createElement("div");
  actions.style.display = "flex";
  actions.style.gap = "8px";
  actions.style.flexWrap = "wrap";
  actions.style.justifyContent = "center";

  if (allowLocateFallback && currentFileName) {
    const btnLocal = document.createElement("button");
    btnLocal.className = "tb-btn tb-accent";
    btnLocal.textContent = "Locate & Load Locally (No 10 MiB Limit)";
    btnLocal.onclick = () => void promptLocateAndAction("load");
    actions.append(btnLocal);

    const btnExternal = document.createElement("button");
    btnExternal.className = "tb-btn";
    btnExternal.textContent = "Open in Native App";
    btnExternal.onclick = () => void executeNativeAction({ kind: "open" });
    actions.append(btnExternal);
  }

  const btnHome = document.createElement("button");
  btnHome.className = "tb-btn";
  btnHome.textContent = "Browse Recent Files";
  btnHome.onclick = () => void openRecentPicker();
  actions.append(btnHome);

  wrap.append(actions);
  viewerBody.append(wrap);
}

// Stream a local file via app_read_file_chunk (supports >10 MiB files!)
async function loadLocalFile(
  filePath: string,
  knownInfo?: FileStatInfo,
  options: { skipIfSame?: boolean } = {},
) {
  let info = knownInfo;
  if (!info) {
    hideToast();
    showLoading("Inspecting file…", filePath);
    const statRes = await app.callServerTool({
      name: "app_stat_file",
      arguments: { filePath },
    });
    info = statRes.structuredContent as unknown as FileStatInfo;
  }

  if (!info || !info.exists) {
    currentLoadKey = "";
    renderErrorState("File not found", info?.path ?? filePath);
    return;
  }

  const key = `local:${info.path}:${info.mtimeMs}:${info.size}`;
  if (options.skipIfSame && currentLoadKey === key && activeViewer) {
    return;
  }
  currentLoadKey = key;
  hideToast();

  currentLocalPath = info.path;
  currentApps = info.apps ?? [];
  setHeader(info.name, info.ext, info.size);

  const totalSize = info.size;
  if (totalSize === 0) {
    renderErrorState("Empty file", `${info.name} is 0 bytes.`);
    return;
  }

  const chunkSize = 512 * 1024;
  const full = new Uint8Array(totalSize);
  let offset = 0;

  try {
    while (offset < totalSize) {
      const pct = Math.round((offset / totalSize) * 100);
      showLoading(
        `Loading ${info.name}…`,
        `${formatBytes(offset)} / ${formatBytes(totalSize)}`,
        pct,
      );

      const res = await app.callServerTool({
        name: "app_read_file_chunk",
        arguments: {
          filePath: info.path,
          offset,
          length: Math.min(chunkSize, totalSize - offset),
        },
      });

      if (res.isError) {
        const errText =
          (res.content?.[0] as { text?: string } | undefined)?.text ?? "Failed reading file chunk.";
        throw new Error(errText);
      }

      const data = res.structuredContent as {
        chunkBase64: string;
        bytesRead: number;
        eof: boolean;
      };
      const bytes = decodeBase64ToBytes(data.chunkBase64);
      full.set(bytes, offset);
      offset += data.bytesRead;
      if (data.eof || data.bytesRead === 0) break;
    }

    await renderBuffer(info.name, full.buffer);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    renderErrorState(`Unable to load ${info.name}`, msg, false);
  }
}

// Load via Antigravity's native antigravity-file:// resource channel (fast path for <=10 MiB)
async function loadAntigravityFile(file: FileRef) {
  const key = `resource:${file.resourceUri}`;
  if (currentLoadKey === key) return;
  currentLoadKey = key;
  currentLocalPath = null;
  currentApps = [];
  hideToast();

  const ext = getExt(file.name);
  setHeader(file.name, ext);
  showLoading(`Loading ${file.name}…`);

  try {
    const res = await app.readServerResource({ uri: file.resourceUri });
    const item = res.contents?.[0];
    if (!item || !("blob" in item) || typeof item.blob !== "string") {
      throw new Error("Host returned empty binary resource.");
    }
    const bytes = decodeBase64ToBytes(item.blob);
    await renderBuffer(file.name, bytes.buffer);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    // Likely exceeded Antigravity's 10 MiB resource cap — attempt automatic local locate!
    showLoading(
      "Direct load limit reached — locating file locally…",
      msg,
    );
    try {
      const locRes = await app.callServerTool({
        name: "app_locate_file",
        arguments: { fileName: file.name },
      });
      const matches = ((locRes.structuredContent as { matches?: LocatedFile[] })?.matches) ?? [];
      if (matches.length === 1) {
        showToast(
          `Loaded via local streaming (${formatBytes(matches[0].size)}) — bypassed 10 MiB direct limit.`,
        );
        await loadLocalFile(matches[0].path);
        return;
      }
      if (matches.length > 1) {
        openLocateModal(
          `Multiple files named "${file.name}" found — pick one to load locally`,
          matches,
          (chosenPath) => void loadLocalFile(chosenPath),
        );
        renderErrorState(
          `${file.name} exceeds Antigravity's 10 MiB direct preview limit`,
          "Select the matching local file in the dialog to stream it directly from disk.",
          true,
        );
        return;
      }
    } catch {
      // Fall through to error screen
    }

    renderErrorState(
      `Could not load ${file.name}`,
      `${msg}. If this file is larger than 10 MiB, click below to locate and stream it locally.`,
      true,
    );
  }
}

// ==================== NATIVE MACOS ACTIONS ====================

function rebuildOpenMenu() {
  openMenu.innerHTML = "";
  const defaultBtn = document.createElement("button");
  defaultBtn.className = "dropdown-item";
  defaultBtn.textContent = "Open in Default App";
  defaultBtn.onclick = () => {
    openMenu.classList.add("hidden");
    void executeNativeAction({ kind: "open" });
  };
  openMenu.append(defaultBtn);

  const fallbackAppsByExt: Record<string, string[]> = {
    ".pptx": ["Microsoft PowerPoint", "Keynote", "WPS Office"],
    ".docx": ["Microsoft Word", "Pages", "WPS Office"],
    ".xlsx": ["Microsoft Excel", "Numbers", "WPS Office"],
    ".xls": ["Microsoft Excel", "Numbers", "WPS Office"],
  };
  const appsToShow =
    currentApps.length > 0 ? currentApps : (fallbackAppsByExt[currentFileExt] ?? []);

  if (appsToShow.length > 0) {
    const sep = document.createElement("div");
    sep.className = "dropdown-sep";
    openMenu.append(sep);
    for (const appName of appsToShow) {
      const btn = document.createElement("button");
      btn.className = "dropdown-item";
      btn.textContent = `Open in ${appName}`;
      btn.onclick = () => {
        openMenu.classList.add("hidden");
        void executeNativeAction({ kind: "open", appName });
      };
      openMenu.append(btn);
    }
  }

  const sep2 = document.createElement("div");
  sep2.className = "dropdown-sep";
  openMenu.append(sep2);

  const finderBtn = document.createElement("button");
  finderBtn.className = "dropdown-item";
  finderBtn.textContent = "Reveal in Finder";
  finderBtn.onclick = () => {
    openMenu.classList.add("hidden");
    void executeNativeAction({ kind: "finder" });
  };
  openMenu.append(finderBtn);
}

type NativeAction =
  | { kind: "open"; appName?: string }
  | { kind: "finder" }
  | { kind: "pdf" };

async function resolveCurrentPathOrPrompt(onResolved: (path: string) => void) {
  if (currentLocalPath) {
    onResolved(currentLocalPath);
    return;
  }
  if (!currentFileName) {
    showToast("No active file selected.", true);
    return;
  }

  showToast(`Locating ${currentFileName} on disk…`, false, 0);
  try {
    const res = await app.callServerTool({
      name: "app_locate_file",
      arguments: {
        fileName: currentFileName,
        expectedSize: currentFileSize > 0 ? currentFileSize : undefined,
      },
    });
    hideToast();
    const matches = ((res.structuredContent as { matches?: LocatedFile[] })?.matches) ?? [];
    const exactMatches = matches.filter((m) => m.exactSizeMatch);

    if (exactMatches.length === 1) {
      currentLocalPath = exactMatches[0].path;
      fileTitle.title = currentLocalPath;
      onResolved(currentLocalPath);
      return;
    }
    if (matches.length === 1) {
      currentLocalPath = matches[0].path;
      fileTitle.title = currentLocalPath;
      onResolved(currentLocalPath);
      return;
    }

    openLocateModal(
      matches.length > 1
        ? `Confirm path for "${currentFileName}"`
        : `Enter path for "${currentFileName}"`,
      matches,
      (chosen) => {
        currentLocalPath = chosen;
        fileTitle.title = chosen;
        onResolved(chosen);
      },
    );
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err), true);
  }
}

async function promptLocateAndAction(mode: "load") {
  if (!currentFileName) return;
  try {
    const res = await app.callServerTool({
      name: "app_locate_file",
      arguments: { fileName: currentFileName },
    });
    const matches = ((res.structuredContent as { matches?: LocatedFile[] })?.matches) ?? [];
    openLocateModal(
      `Locate "${currentFileName}" to load locally`,
      matches,
      (chosen) => {
        if (mode === "load") void loadLocalFile(chosen);
      },
    );
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err), true);
  }
}

async function executeNativeAction(action: NativeAction) {
  await resolveCurrentPathOrPrompt(async (filePath) => {
    if (action.kind === "pdf") {
      btnPdf.disabled = true;
      btnPdf.textContent = "Converting…";
      showToast("Converting to high-fidelity PDF via native macOS app…", false, 0);
      try {
        const res = await app.callServerTool({
          name: "app_convert_to_pdf",
          arguments: { filePath },
        });
        const data = res.structuredContent as {
          ok?: boolean;
          pdfPath?: string;
          pdfFileUri?: string;
          engine?: string;
          error?: string;
        };
        if (res.isError || !data?.ok || !data.pdfFileUri) {
          throw new Error(data?.error ?? "PDF conversion failed.");
        }

        // Open converted PDF directly in Antigravity's native PDF viewer tab!
        try {
          const toggleRes = await app.request(
            {
              method: "com.google.antigravity/toggle-aux-pane",
              params: {
                tabType: "fileView",
                uri: data.pdfFileUri,
              },
            },
            ToggleAuxPaneResultSchema,
          );
          if (toggleRes?.isError) {
            showToast(`PDF saved (${data.engine}): ${data.pdfPath}`, false, 6000);
          } else {
            showToast(`Opened high-fidelity PDF in side panel (${data.engine}).`);
          }
        } catch {
          showToast(`PDF exported (${data.engine}): ${data.pdfPath}`, false, 6000);
        }
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true, 8000);
      } finally {
        btnPdf.disabled = false;
        btnPdf.textContent = "HD PDF";
      }
      return;
    }

    try {
      const res = await app.callServerTool({
        name: "app_open_external",
        arguments: {
          filePath,
          appName: action.kind === "open" ? action.appName : undefined,
          revealInFinder: action.kind === "finder" ? true : undefined,
        },
      });
      const data = res.structuredContent as { ok?: boolean; message?: string };
      showToast(data?.message ?? "Done.", Boolean(res.isError || !data?.ok));
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  });
}

function openLocateModal(
  title: string,
  matches: LocatedFile[],
  onSelect: (filePath: string) => void,
) {
  modalTitle.textContent = title;
  modalBody.innerHTML = "";

  const form = document.createElement("form");
  form.className = "path-form";
  const input = document.createElement("input");
  input.className = "path-input";
  input.placeholder = "/path/to/file.pptx or ~/Desktop/file.pptx";
  if (matches[0]) input.value = matches[0].path;
  const submit = document.createElement("button");
  submit.type = "submit";
  submit.className = "tb-btn active";
  submit.textContent = "Use Path";
  form.append(input, submit);
  form.onsubmit = (e) => {
    e.preventDefault();
    const val = input.value.trim();
    if (!val) return;
    locateModal.classList.add("hidden");
    onSelect(val);
  };
  modalBody.append(form);

  if (matches.length > 0) {
    const list = document.createElement("div");
    list.className = "recent-list";
    for (const m of matches) {
      const row = document.createElement("button");
      row.type = "button";
      row.className = "recent-row";
      row.innerHTML = `
        <div class="recent-info">
          <div class="recent-name"></div>
          <div class="recent-dir"></div>
        </div>
        <span class="recent-size">${formatBytes(m.size)}${m.exactSizeMatch ? " ✓" : ""}</span>
      `;
      (row.querySelector(".recent-name") as HTMLElement).textContent = m.name;
      (row.querySelector(".recent-dir") as HTMLElement).textContent = m.dir;
      row.onclick = () => {
        locateModal.classList.add("hidden");
        onSelect(m.path);
      };
      list.append(row);
    }
    modalBody.append(list);
  }

  locateModal.classList.remove("hidden");
  input.focus();
}

// ==================== RECENT PICKER VIEW ====================

async function openRecentPicker(initialFiles?: LocatedFile[]) {
  activeViewer?.destroy();
  activeViewer = null;
  currentLoadKey = "picker";
  currentLocalPath = null;
  currentFileName = "";
  extBadge.classList.add("hidden");
  fileTitle.textContent = "Office Preview";
  fileMeta.textContent = "PPTX · DOCX · XLSX · XLS";
  viewerControls.innerHTML = "";
  nativeActions.classList.add("hidden");

  let recentFiles = initialFiles;
  if (!recentFiles) {
    showLoading("Scanning recent Office files…");
    try {
      const res = await app.callServerTool({
        name: "app_recent_files",
        arguments: {},
      });
      recentFiles = ((res.structuredContent as { recentFiles?: LocatedFile[] })?.recentFiles) ?? [];
    } catch {
      recentFiles = [];
    }
  }

  viewerBody.innerHTML = "";
  const shell = document.createElement("div");
  shell.className = "picker-shell";

  const hero = document.createElement("div");
  hero.className = "picker-hero";
  hero.innerHTML = `
    <h2>Office Preview</h2>
    <p>Click any <code>.pptx</code>, <code>.docx</code>, <code>.xlsx</code>, or <code>.xls</code> file in Antigravity to preview it automatically, or open a local file below (supports &gt;10 MiB files).</p>
  `;

  const pathForm = document.createElement("form");
  pathForm.className = "path-form";
  const pathInput = document.createElement("input");
  pathInput.className = "path-input";
  pathInput.placeholder = "Paste local file path (e.g. ~/Desktop/deck.pptx)…";
  const openBtn = document.createElement("button");
  openBtn.type = "submit";
  openBtn.className = "tb-btn active";
  openBtn.textContent = "Preview";
  pathForm.append(pathInput, openBtn);
  pathForm.onsubmit = (e) => {
    e.preventDefault();
    const val = pathInput.value.trim();
    if (val) void loadLocalFile(val);
  };

  const dropZone = document.createElement("div");
  dropZone.className = "drop-zone";
  dropZone.textContent = "Or drag & drop a .pptx, .docx, .xlsx, or .xls file here";

  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropZone.classList.add("drag-over");
  });
  dropZone.addEventListener("dragleave", () => {
    dropZone.classList.remove("drag-over");
  });
  dropZone.addEventListener("drop", async (e) => {
    e.preventDefault();
    dropZone.classList.remove("drag-over");
    const file = e.dataTransfer?.files?.[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    currentLocalPath = null;
    await renderBuffer(file.name, buf);
  });

  const recentHdr = document.createElement("div");
  recentHdr.className = "recent-header";
  const h3 = document.createElement("h3");
  h3.textContent = "Recent Office Files";
  const pills = document.createElement("div");
  pills.className = "filter-pills";

  let activeFilter = "all";
  const listEl = document.createElement("div");
  listEl.className = "recent-list";

  function renderRecentList() {
    listEl.innerHTML = "";
    const filtered = (recentFiles ?? []).filter((f) => {
      if (activeFilter === "all") return true;
      const e = getExt(f.name);
      if (activeFilter === "excel") return e === ".xlsx" || e === ".xls";
      return e === `.${activeFilter}`;
    });

    if (filtered.length === 0) {
      listEl.innerHTML = '<div class="empty-state">No matching recent Office files found.</div>';
      return;
    }

    for (const f of filtered) {
      const e = getExt(f.name).replace(".", "");
      const row = document.createElement("button");
      row.type = "button";
      row.className = "recent-row";
      row.innerHTML = `
        <span class="ext-badge ${e}">${e.toUpperCase()}</span>
        <div class="recent-info">
          <div class="recent-name"></div>
          <div class="recent-dir"></div>
        </div>
        <span class="recent-size">${formatBytes(f.size)}</span>
      `;
      (row.querySelector(".recent-name") as HTMLElement).textContent = f.name;
      (row.querySelector(".recent-dir") as HTMLElement).textContent = f.dir;
      row.onclick = () => void loadLocalFile(f.path);
      listEl.append(row);
    }
  }

  for (const [id, label] of [
    ["all", "All"],
    ["pptx", "PPTX"],
    ["docx", "DOCX"],
    ["excel", "Excel"],
  ] as const) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `tb-btn ${id === activeFilter ? "active" : ""}`;
    b.textContent = label;
    b.onclick = () => {
      activeFilter = id;
      pills.querySelectorAll("button").forEach((el) => el.classList.remove("active"));
      b.classList.add("active");
      renderRecentList();
    };
    pills.append(b);
  }

  recentHdr.append(h3, pills);
  shell.append(hero, pathForm, dropZone, recentHdr, listEl);
  viewerBody.append(shell);
  renderRecentList();
}

// ==================== GLOBAL UI WIRING ====================

btnPdf.onclick = () => void executeNativeAction({ kind: "pdf" });

btnOpenMenu.onclick = (e) => {
  e.stopPropagation();
  openMenu.classList.toggle("hidden");
};

document.addEventListener("click", () => {
  openMenu.classList.add("hidden");
});

modalClose.onclick = () => {
  locateModal.classList.add("hidden");
};
locateModal.onclick = (e) => {
  if (e.target === locateModal) locateModal.classList.add("hidden");
};

// ==================== MCP APP BOOTSTRAP ====================

function applyHostContext(ctx: ReturnType<App["getHostContext"]>) {
  if (!ctx) return;
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

// Register all handlers BEFORE connect() so no host notification is missed
app.onhostcontextchanged = (ctx) => {
  applyHostContext(ctx as ReturnType<App["getHostContext"]>);
};

app.ontoolinput = ({ arguments: args }) => {
  const input = (args ?? {}) as { file?: FileRef; filePath?: string };
  if (input.file?.resourceUri) {
    void loadAntigravityFile(input.file);
  } else if (input.filePath) {
    showLoading("Opening file…", input.filePath);
  }
};

app.ontoolresult = (result) => {
  const data = (result.structuredContent ?? {}) as {
    mode?: string;
    file?: FileRef | null;
    fileInfo?: FileStatInfo;
    recentFiles?: LocatedFile[];
    error?: string;
  };

  if (data.mode === "file" && data.file?.resourceUri) {
    void loadAntigravityFile(data.file);
  } else if (data.mode === "local" && data.fileInfo) {
    void loadLocalFile(data.fileInfo.path, data.fileInfo, { skipIfSame: true });
  } else if (data.mode === "error") {
    renderErrorState("Could not open file", data.error ?? "Unknown error.");
  } else if (data.mode === "picker") {
    void openRecentPicker(data.recentFiles);
  }
};

app.ontoolcancelled = () => {
  showToast("Operation cancelled.", true);
};

async function bootstrap() {
  try {
    await app.connect();
    applyHostContext(app.getHostContext());
  } catch (err) {
    renderErrorState(
      "MCP App connection failed",
      err instanceof Error ? err.message : String(err),
    );
  }
}

void bootstrap();

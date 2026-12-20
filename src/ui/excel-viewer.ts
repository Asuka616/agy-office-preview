import * as XLSX from "xlsx";
import type { ViewerHandle } from "./pptx-viewer.js";

const PAGE_SIZE = 200;

interface CellData {
  ref: string;
  display: string;
  formula?: string;
  raw: unknown;
  isNumber: boolean;
}

export async function renderExcelViewer(
  buffer: ArrayBuffer,
  toolbarSlot: HTMLElement,
  bodySlot: HTMLElement,
): Promise<ViewerHandle> {
  toolbarSlot.innerHTML = "";
  bodySlot.innerHTML = "";

  const workbook = XLSX.read(buffer, {
    type: "array",
    cellFormula: true,
    cellDates: true,
    cellNF: true,
  });

  const sheetNames = workbook.SheetNames;
  if (sheetNames.length === 0) {
    bodySlot.innerHTML = '<div class="empty-state">This workbook contains no sheets.</div>';
    return { destroy() {} };
  }

  let activeSheetIdx = 0;
  let freezeHeaderRow = true;
  let searchQuery = "";
  let sortCol: number | null = null;
  let sortDir: "asc" | "desc" = "asc";
  let currentPage = 0;

  // Toolbar controls
  const searchInput = document.createElement("input");
  searchInput.className = "tb-search";
  searchInput.type = "search";
  searchInput.placeholder = "Filter rows…";

  const btnFreeze = document.createElement("button");
  btnFreeze.className = "tb-btn active";
  btnFreeze.title = "Treat Row 1 as sticky header";
  btnFreeze.textContent = "Header Row";

  const btnCopyCsv = document.createElement("button");
  btnCopyCsv.className = "tb-btn";
  btnCopyCsv.title = "Copy current sheet as CSV";
  btnCopyCsv.textContent = "Copy CSV";

  const statsSpan = document.createElement("span");
  statsSpan.className = "tb-stats";

  toolbarSlot.append(searchInput, btnFreeze, btnCopyCsv, statsSpan);

  // Main layout: [formula bar] + [scrollable grid] + [pagination bar] + [sheet tabs]
  const root = document.createElement("div");
  root.className = "excel-layout";

  const formulaBar = document.createElement("div");
  formulaBar.className = "excel-formula-bar";
  formulaBar.innerHTML = `
    <span class="fx-ref">A1</span>
    <span class="fx-label">fx</span>
    <span class="fx-value">Select a cell to inspect its value or formula</span>
  `;

  const gridScroll = document.createElement("div");
  gridScroll.className = "excel-grid-scroll";

  const pagerBar = document.createElement("div");
  pagerBar.className = "excel-pager hidden";

  const sheetTabs = document.createElement("div");
  sheetTabs.className = "excel-sheet-tabs";

  root.append(formulaBar, gridScroll, pagerBar, sheetTabs);
  bodySlot.append(root);

  function parseSheet(sheetName: string) {
    const ws = workbook.Sheets[sheetName];
    const ref = ws["!ref"];
    if (!ref) {
      return {
        rows: [] as CellData[][],
        numRows: 0,
        numCols: 0,
        merges: [] as XLSX.Range[],
        colWidths: [] as number[],
      };
    }

    const range = XLSX.utils.decode_range(ref);
    const numRows = range.e.r - range.s.r + 1;
    const numCols = Math.min(200, range.e.c - range.s.c + 1); // Cap ultra-wide sparse sheets

    const rows: CellData[][] = [];
    for (let r = range.s.r; r <= range.e.r; r++) {
      const row: CellData[] = [];
      for (let c = range.s.c; c < range.s.c + numCols; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) {
          row.push({ ref: addr, display: "", raw: "", isNumber: false });
        } else {
          let display = "";
          if (typeof cell.w === "string") {
            display = cell.w;
          } else if (cell.v instanceof Date) {
            display = cell.v.toISOString().slice(0, 10);
          } else if (cell.v !== undefined && cell.v !== null) {
            display = String(cell.v);
          }
          row.push({
            ref: addr,
            display,
            formula: cell.f ? `=${cell.f}` : undefined,
            raw: cell.v ?? "",
            isNumber: cell.t === "n",
          });
        }
      }
      rows.push(row);
    }

    const merges = (ws["!merges"] ?? []).map((m) => ({
      s: { r: m.s.r - range.s.r, c: m.s.c - range.s.c },
      e: { r: m.e.r - range.s.r, c: m.e.c - range.s.c },
    }));

    const colWidths = (ws["!cols"] ?? []).map((col) => {
      if (!col) return 110;
      if (col.wpx) return Math.min(360, Math.max(54, col.wpx));
      if (col.wch) return Math.min(360, Math.max(54, col.wch * 8 + 16));
      return 110;
    });

    return { rows, numRows, numCols, merges, colWidths };
  }

  let parsed = parseSheet(sheetNames[activeSheetIdx]);

  function renderTabs() {
    sheetTabs.innerHTML = "";
    sheetNames.forEach((name, idx) => {
      const btn = document.createElement("button");
      btn.className = `sheet-tab ${idx === activeSheetIdx ? "active" : ""}`;
      btn.textContent = name;
      btn.onclick = () => {
        if (idx === activeSheetIdx) return;
        activeSheetIdx = idx;
        sortCol = null;
        currentPage = 0;
        parsed = parseSheet(sheetNames[activeSheetIdx]);
        renderTabs();
        renderGrid();
      };
      sheetTabs.append(btn);
    });
  }

  function renderGrid() {
    gridScroll.innerHTML = "";
    const { rows, numRows, numCols, merges } = parsed;

    if (numRows === 0 || numCols === 0) {
      gridScroll.innerHTML = '<div class="empty-state">Sheet is empty.</div>';
      statsSpan.textContent = "0 × 0";
      pagerBar.classList.add("hidden");
      return;
    }

    const q = searchQuery.trim().toLowerCase();
    const isTransformed = Boolean(q) || sortCol !== null;

    // Separate optional header row from body rows
    const headerRowData = freezeHeaderRow && rows.length > 0 ? rows[0] : null;
    const bodyStartOrigIdx = headerRowData ? 1 : 0;

    let indexedBody = rows.slice(bodyStartOrigIdx).map((row, idx) => ({
      origRowIdx: idx + bodyStartOrigIdx,
      row,
    }));

    if (q) {
      indexedBody = indexedBody.filter(({ row }) =>
        row.some((cell) => cell.display.toLowerCase().includes(q)),
      );
    }

    if (sortCol !== null) {
      const col = sortCol;
      const mult = sortDir === "asc" ? 1 : -1;
      indexedBody.sort((a, b) => {
        const ca = a.row[col];
        const cb = b.row[col];
        if (ca?.isNumber && cb?.isNumber) {
          return (Number(ca.raw) - Number(cb.raw)) * mult;
        }
        return (ca?.display ?? "").localeCompare(cb?.display ?? "", undefined, {
          numeric: true,
          sensitivity: "base",
        }) * mult;
      });
    }

    const totalBodyRows = indexedBody.length;
    const totalPages = Math.max(1, Math.ceil(totalBodyRows / PAGE_SIZE));
    currentPage = Math.max(0, Math.min(totalPages - 1, currentPage));
    const pageStart = currentPage * PAGE_SIZE;
    const pageRows = indexedBody.slice(pageStart, pageStart + PAGE_SIZE);

    statsSpan.textContent = q
      ? `${totalBodyRows} / ${numRows - bodyStartOrigIdx} rows · ${numCols} cols`
      : `${numRows} rows · ${numCols} cols`;

    // Build merge maps only when not filtered/sorted
    const mergeStart = new Map<string, { rowSpan: number; colSpan: number }>();
    const mergeCovered = new Set<string>();
    if (!isTransformed && merges.length > 0) {
      const minR = pageRows[0]?.origRowIdx ?? 0;
      const maxR = pageRows[pageRows.length - 1]?.origRowIdx ?? 0;
      for (const m of merges) {
        if (m.e.r < minR && !(headerRowData && m.s.r === 0)) continue;
        if (m.s.r > maxR) continue;
        const rowSpan = Math.min(m.e.r, maxR) - m.s.r + 1;
        const colSpan = Math.min(m.e.c, numCols - 1) - m.s.c + 1;
        if (rowSpan < 1 || colSpan < 1) continue;
        mergeStart.set(`${m.s.r}:${m.s.c}`, { rowSpan, colSpan });
        for (let r = m.s.r; r <= Math.min(m.e.r, maxR); r++) {
          for (let c = m.s.c; c <= Math.min(m.e.c, numCols - 1); c++) {
            if (r === m.s.r && c === m.s.c) continue;
            mergeCovered.add(`${r}:${c}`);
          }
        }
      }
    }

    const table = document.createElement("table");
    table.className = "excel-table";

    const thead = document.createElement("thead");

    // Column letters row (A, B, C...)
    const colHeaderTr = document.createElement("tr");
    colHeaderTr.className = "excel-col-letters";
    const cornerTh = document.createElement("th");
    cornerTh.className = "excel-row-num excel-corner";
    cornerTh.textContent = "";
    colHeaderTr.append(cornerTh);

    for (let c = 0; c < numCols; c++) {
      const th = document.createElement("th");
      const letter = XLSX.utils.encode_col(c);
      const arrow = sortCol === c ? (sortDir === "asc" ? " ▲" : " ▼") : "";
      th.textContent = `${letter}${arrow}`;
      th.className = sortCol === c ? "sorted" : "";
      th.title = `Click to sort column ${letter}`;
      th.onclick = () => {
        if (sortCol === c) {
          if (sortDir === "asc") {
            sortDir = "desc";
          } else {
            sortCol = null;
          }
        } else {
          sortCol = c;
          sortDir = "asc";
        }
        currentPage = 0;
        renderGrid();
      };
      colHeaderTr.append(th);
    }
    thead.append(colHeaderTr);

    // Optional frozen Row 1 header
    if (headerRowData) {
      const tr = document.createElement("tr");
      tr.className = "excel-frozen-header";
      const numTh = document.createElement("th");
      numTh.className = "excel-row-num";
      numTh.textContent = "1";
      tr.append(numTh);

      for (let c = 0; c < numCols; c++) {
        if (mergeCovered.has(`0:${c}`)) continue;
        const cell = headerRowData[c];
        const th = document.createElement("th");
        const span = mergeStart.get(`0:${c}`);
        if (span) {
          if (span.colSpan > 1) th.colSpan = span.colSpan;
          if (span.rowSpan > 1) th.rowSpan = span.rowSpan;
        }
        th.textContent = cell?.display ?? "";
        th.onclick = () => selectCell(th, cell);
        tr.append(th);
      }
      thead.append(tr);
    }

    table.append(thead);

    const tbody = document.createElement("tbody");
    for (const { origRowIdx, row } of pageRows) {
      const tr = document.createElement("tr");
      const numTd = document.createElement("td");
      numTd.className = "excel-row-num";
      numTd.textContent = String(origRowIdx + 1);
      tr.append(numTd);

      for (let c = 0; c < numCols; c++) {
        if (mergeCovered.has(`${origRowIdx}:${c}`)) continue;
        const cell = row[c];
        const td = document.createElement("td");
        if (cell.isNumber) td.classList.add("num");
        if (cell.formula) td.classList.add("has-formula");
        const span = mergeStart.get(`${origRowIdx}:${c}`);
        if (span) {
          if (span.colSpan > 1) td.colSpan = span.colSpan;
          if (span.rowSpan > 1) td.rowSpan = span.rowSpan;
        }
        td.textContent = cell.display;
        td.onclick = () => selectCell(td, cell);
        tr.append(td);
      }
      tbody.append(tr);
    }
    table.append(tbody);
    gridScroll.append(table);

    // Pagination bar
    if (totalPages > 1) {
      pagerBar.classList.remove("hidden");
      pagerBar.innerHTML = "";
      const prevBtn = document.createElement("button");
      prevBtn.className = "tb-btn";
      prevBtn.textContent = "← Prev";
      prevBtn.disabled = currentPage === 0;
      prevBtn.onclick = () => {
        currentPage--;
        renderGrid();
        gridScroll.scrollTop = 0;
      };

      const info = document.createElement("span");
      info.className = "pager-info";
      info.textContent = `Rows ${pageStart + 1}–${Math.min(pageStart + PAGE_SIZE, totalBodyRows)} of ${totalBodyRows} (Page ${currentPage + 1}/${totalPages})`;

      const nextBtn = document.createElement("button");
      nextBtn.className = "tb-btn";
      nextBtn.textContent = "Next →";
      nextBtn.disabled = currentPage >= totalPages - 1;
      nextBtn.onclick = () => {
        currentPage++;
        renderGrid();
        gridScroll.scrollTop = 0;
      };

      pagerBar.append(prevBtn, info, nextBtn);
    } else {
      pagerBar.classList.add("hidden");
    }
  }

  let selectedEl: HTMLElement | null = null;
  function selectCell(el: HTMLElement, cell: CellData) {
    selectedEl?.classList.remove("selected");
    selectedEl = el;
    el.classList.add("selected");

    const refEl = formulaBar.querySelector(".fx-ref") as HTMLElement;
    const valEl = formulaBar.querySelector(".fx-value") as HTMLElement;
    refEl.textContent = cell.ref;
    if (cell.formula) {
      valEl.textContent = `${cell.formula}   →   ${cell.display}`;
    } else {
      valEl.textContent = cell.display || "(empty)";
    }
  }

  let searchTimer: number | undefined;
  searchInput.oninput = () => {
    window.clearTimeout(searchTimer);
    searchTimer = window.setTimeout(() => {
      searchQuery = searchInput.value;
      currentPage = 0;
      renderGrid();
    }, 150);
  };

  btnFreeze.onclick = () => {
    freezeHeaderRow = !freezeHeaderRow;
    btnFreeze.classList.toggle("active", freezeHeaderRow);
    renderGrid();
  };

  btnCopyCsv.onclick = async () => {
    const ws = workbook.Sheets[sheetNames[activeSheetIdx]];
    const csv = XLSX.utils.sheet_to_csv(ws);
    try {
      await navigator.clipboard.writeText(csv);
      btnCopyCsv.textContent = "Copied!";
      setTimeout(() => {
        btnCopyCsv.textContent = "Copy CSV";
      }, 1500);
    } catch {
      btnCopyCsv.textContent = "Copy failed";
      setTimeout(() => {
        btnCopyCsv.textContent = "Copy CSV";
      }, 1500);
    }
  };

  renderTabs();
  renderGrid();

  return {
    destroy() {
      window.clearTimeout(searchTimer);
    },
  };
}

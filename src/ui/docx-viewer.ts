import { renderAsync } from "docx-preview";
import type { ViewerHandle } from "./pptx-viewer.js";

interface HeadingItem {
  text: string;
  level: number;
  el: HTMLElement;
}

export async function renderDocxViewer(
  buffer: ArrayBuffer,
  toolbarSlot: HTMLElement,
  bodySlot: HTMLElement,
): Promise<ViewerHandle> {
  toolbarSlot.innerHTML = "";
  bodySlot.innerHTML = "";

  const root = document.createElement("div");
  root.className = "docx-layout";

  const sidebar = document.createElement("aside");
  sidebar.className = "doc-sidebar docx-sidebar";

  const viewport = document.createElement("div");
  viewport.className = "docx-viewport";

  const scaleOuter = document.createElement("div");
  scaleOuter.className = "docx-scale-outer";

  const styleHost = document.createElement("div");
  const contentHost = document.createElement("div");
  contentHost.className = "docx-content-host";

  scaleOuter.append(styleHost, contentHost);
  viewport.append(scaleOuter);
  root.append(sidebar, viewport);
  bodySlot.append(root);

  let showOutline = false;
  let pageMode = true;
  let zoomMode: "fit" | number = "fit";
  let headings: HeadingItem[] = [];
  let searchMatches: HTMLElement[] = [];
  let matchIndex = -1;

  // Toolbar controls
  const btnOutline = document.createElement("button");
  btnOutline.className = "tb-btn";
  btnOutline.title = "Toggle Document Outline";
  btnOutline.textContent = "Outline";

  const btnFlow = document.createElement("button");
  btnFlow.className = "tb-btn";
  btnFlow.title = "Switch between Page View and Continuous Flow";
  btnFlow.textContent = "Flow View";

  const zoomSelect = document.createElement("select");
  zoomSelect.className = "tb-select";
  zoomSelect.title = "Zoom";
  for (const [val, label] of [
    ["fit", "Fit Width"],
    ["0.75", "75%"],
    ["1", "100%"],
    ["1.25", "125%"],
    ["1.5", "150%"],
  ] as const) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = label;
    zoomSelect.append(opt);
  }

  const searchWrap = document.createElement("div");
  searchWrap.className = "tb-search-group";

  const searchInput = document.createElement("input");
  searchInput.className = "tb-search";
  searchInput.type = "search";
  searchInput.placeholder = "Find in document…";

  const matchBadge = document.createElement("span");
  matchBadge.className = "tb-match-badge hidden";

  searchWrap.append(searchInput, matchBadge);
  toolbarSlot.append(btnOutline, btnFlow, zoomSelect, searchWrap);

  async function renderDocument() {
    styleHost.innerHTML = "";
    contentHost.innerHTML = "";
    clearHighlights();

    await renderAsync(buffer, contentHost, styleHost, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: !pageMode,
      ignoreHeight: !pageMode,
      ignoreFonts: false,
      breakPages: pageMode,
      renderHeaders: pageMode,
      renderFooters: pageMode,
      renderFootnotes: true,
      renderEndnotes: true,
      useBase64URL: true,
    });

    extractHeadings();
    renderOutline();
    requestAnimationFrame(applyScale);
  }

  function extractHeadings() {
    headings = [];
    const seen = new Set<HTMLElement>();
    const candidates = contentHost.querySelectorAll<HTMLElement>(
      "h1, h2, h3, h4, p[class*='heading'], p[class*='Heading'], p[class*='Title'], p[class*='title']",
    );
    candidates.forEach((el) => {
      if (seen.has(el)) return;
      const text = (el.textContent ?? "").trim().replace(/\s+/g, " ");
      if (!text || text.length > 140) return;
      seen.add(el);
      let level = 1;
      const tag = el.tagName.toLowerCase();
      if (tag.startsWith("h")) {
        level = parseInt(tag.slice(1), 10) || 1;
      } else {
        const m = el.className.match(/heading[_-]?(\d)/i);
        if (m) level = parseInt(m[1], 10) || 1;
      }
      headings.push({ text, level: Math.min(4, Math.max(1, level)), el });
    });
  }

  function renderOutline() {
    sidebar.classList.toggle("open", showOutline);
    sidebar.innerHTML = "";
    const hdr = document.createElement("div");
    hdr.className = "sidebar-header";
    hdr.textContent = `Outline (${headings.length})`;
    sidebar.append(hdr);

    const list = document.createElement("div");
    list.className = "sidebar-list";
    if (headings.length === 0) {
      const empty = document.createElement("div");
      empty.className = "sidebar-empty";
      empty.textContent = "No headings detected";
      list.append(empty);
    } else {
      for (const h of headings) {
        const btn = document.createElement("button");
        btn.className = `outline-item outline-level-${h.level}`;
        btn.textContent = h.text;
        btn.onclick = () => {
          h.el.scrollIntoView({ behavior: "smooth", block: "start" });
        };
        list.append(btn);
      }
    }
    sidebar.append(list);
  }

  function applyScale() {
    const wrapper = contentHost.querySelector<HTMLElement>(".docx-wrapper");
    if (!wrapper) return;

    if (!pageMode) {
      contentHost.style.transform = "";
      contentHost.style.width = "100%";
      scaleOuter.style.width = "100%";
      scaleOuter.style.height = "auto";
      return;
    }

    // Measure widest rendered page section
    const sections = Array.from(wrapper.querySelectorAll<HTMLElement>("section.docx"));
    let naturalWidth = 820;
    for (const sec of sections) {
      const w = sec.offsetWidth;
      if (w > naturalWidth) naturalWidth = w;
    }
    const targetNatural = naturalWidth + 48;
    const availWidth = Math.max(260, viewport.clientWidth - 24);
    const scale = zoomMode === "fit" ? Math.min(1.25, availWidth / targetNatural) : zoomMode;

    contentHost.style.width = `${targetNatural}px`;
    contentHost.style.transform = `scale(${scale})`;
    contentHost.style.transformOrigin = "top left";

    const naturalHeight = contentHost.scrollHeight;
    scaleOuter.style.width = `${Math.round(targetNatural * scale)}px`;
    scaleOuter.style.height = `${Math.round(naturalHeight * scale)}px`;
  }

  function clearHighlights() {
    const marks = contentHost.querySelectorAll("mark.office-search-hit");
    marks.forEach((m) => {
      const parent = m.parentNode;
      if (!parent) return;
      parent.replaceChild(document.createTextNode(m.textContent ?? ""), m);
      parent.normalize();
    });
    searchMatches = [];
    matchIndex = -1;
    matchBadge.classList.add("hidden");
  }

  function runSearch(query: string) {
    clearHighlights();
    const q = query.trim();
    if (!q) return;

    const lower = q.toLowerCase();
    const walker = document.createTreeWalker(contentHost, NodeFilter.SHOW_TEXT);
    const textNodes: Text[] = [];
    let node: Node | null;
    while ((node = walker.nextNode())) {
      const t = node as Text;
      if (t.nodeValue && t.nodeValue.toLowerCase().includes(lower)) {
        textNodes.push(t);
      }
    }

    for (const textNode of textNodes) {
      const val = textNode.nodeValue ?? "";
      const valLower = val.toLowerCase();
      let lastIdx = 0;
      let idx = valLower.indexOf(lower, lastIdx);
      if (idx === -1) continue;

      const frag = document.createDocumentFragment();
      while (idx !== -1) {
        if (idx > lastIdx) {
          frag.append(document.createTextNode(val.slice(lastIdx, idx)));
        }
        const mark = document.createElement("mark");
        mark.className = "office-search-hit";
        mark.textContent = val.slice(idx, idx + q.length);
        frag.append(mark);
        searchMatches.push(mark);
        lastIdx = idx + q.length;
        idx = valLower.indexOf(lower, lastIdx);
      }
      if (lastIdx < val.length) {
        frag.append(document.createTextNode(val.slice(lastIdx)));
      }
      textNode.parentNode?.replaceChild(frag, textNode);
    }

    if (searchMatches.length > 0) {
      jumpMatch(0);
    } else {
      matchBadge.textContent = "0";
      matchBadge.classList.remove("hidden");
    }
  }

  function jumpMatch(nextIdx: number) {
    if (searchMatches.length === 0) return;
    if (matchIndex >= 0 && searchMatches[matchIndex]) {
      searchMatches[matchIndex].classList.remove("current");
    }
    matchIndex = ((nextIdx % searchMatches.length) + searchMatches.length) % searchMatches.length;
    const cur = searchMatches[matchIndex];
    cur.classList.add("current");
    cur.scrollIntoView({ behavior: "smooth", block: "center" });
    matchBadge.textContent = `${matchIndex + 1}/${searchMatches.length}`;
    matchBadge.classList.remove("hidden");
  }

  btnOutline.onclick = () => {
    showOutline = !showOutline;
    btnOutline.classList.toggle("active", showOutline);
    renderOutline();
    requestAnimationFrame(applyScale);
  };

  btnFlow.onclick = () => {
    pageMode = !pageMode;
    btnFlow.textContent = pageMode ? "Flow View" : "Page View";
    btnFlow.classList.toggle("active", !pageMode);
    void renderDocument();
  };

  zoomSelect.onchange = () => {
    zoomMode = zoomSelect.value === "fit" ? "fit" : parseFloat(zoomSelect.value);
    applyScale();
  };

  let searchTimer: number | undefined;
  searchInput.oninput = () => {
    window.clearTimeout(searchTimer);
    searchTimer = window.setTimeout(() => runSearch(searchInput.value), 160);
  };

  searchInput.onkeydown = (e) => {
    if (e.key === "Enter" && searchMatches.length > 0) {
      e.preventDefault();
      jumpMatch(e.shiftKey ? matchIndex - 1 : matchIndex + 1);
    }
  };

  const resizeObserver = new ResizeObserver(() => {
    applyScale();
  });
  resizeObserver.observe(viewport);

  await renderDocument();

  return {
    destroy() {
      window.clearTimeout(searchTimer);
      resizeObserver.disconnect();
    },
  };
}

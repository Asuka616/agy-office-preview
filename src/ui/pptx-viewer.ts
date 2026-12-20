import JSZip from "jszip";
import { init as initPptxPreview } from "pptx-preview";

export interface ViewerHandle {
  destroy(): void;
}

interface SlideMeta {
  index: number;
  title: string;
  text: string;
  notes: string;
}

function extractXmlText(xml: string): string[] {
  try {
    const parser = new DOMParser();
    const doc = parser.parseFromString(xml, "application/xml");
    const paragraphs = Array.from(doc.getElementsByTagNameNS("*", "p"));
    const lines: string[] = [];
    for (const p of paragraphs) {
      const runs = Array.from(p.getElementsByTagNameNS("*", "t"));
      const text = runs
        .map((t) => t.textContent ?? "")
        .join("")
        .trim();
      if (text) lines.push(text);
    }
    return lines;
  } catch {
    return [];
  }
}

async function extractPptxMetadata(buffer: ArrayBuffer): Promise<SlideMeta[]> {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)\.xml/i)?.[1] ?? "0", 10);
      const nb = parseInt(b.match(/slide(\d+)\.xml/i)?.[1] ?? "0", 10);
      return na - nb;
    });

  const metas: SlideMeta[] = [];
  for (let i = 0; i < slideFiles.length; i++) {
    const slidePath = slideFiles[i];
    const slideNum = slidePath.match(/slide(\d+)\.xml/i)?.[1] ?? String(i + 1);
    const slideXml = await zip.file(slidePath)?.async("text");
    const lines = slideXml ? extractXmlText(slideXml) : [];
    const title = lines[0]?.slice(0, 80) || `Slide ${i + 1}`;
    const text = lines.join("\n");

    // Try to locate corresponding speaker notes via slide relationships
    let notes = "";
    const relsPath = `ppt/slides/_rels/slide${slideNum}.xml.rels`;
    const relsXml = await zip.file(relsPath)?.async("text");
    if (relsXml) {
      const match = relsXml.match(/Target="([^"]*notesSlide\d+\.xml)"/i);
      if (match) {
        const rawTarget = match[1].replace(/^\.\.\//, "ppt/");
        const notePath = rawTarget.startsWith("ppt/") ? rawTarget : `ppt/notesSlides/${rawTarget.split("/").pop()}`;
        const noteXml = await zip.file(notePath)?.async("text");
        if (noteXml) {
          const noteLines = extractXmlText(noteXml).filter(
            (l) => l !== slideNum && !/^\d+$/.test(l),
          );
          notes = noteLines.join("\n");
        }
      }
    }

    metas.push({
      index: i,
      title,
      text,
      notes,
    });
  }
  return metas;
}

export async function renderPptxViewer(
  buffer: ArrayBuffer,
  toolbarSlot: HTMLElement,
  bodySlot: HTMLElement,
): Promise<ViewerHandle> {
  toolbarSlot.innerHTML = "";
  bodySlot.innerHTML = "";

  // Extract slide outline & speaker notes in parallel with preview initialization
  const metaPromise = extractPptxMetadata(buffer).catch(() => [] as SlideMeta[]);

  // Build layout: [outline sidebar] + [main stage + notes drawer]
  const root = document.createElement("div");
  root.className = "pptx-layout";

  const sidebar = document.createElement("aside");
  sidebar.className = "doc-sidebar pptx-sidebar";

  const mainCol = document.createElement("div");
  mainCol.className = "pptx-main-col";

  const stageViewport = document.createElement("div");
  stageViewport.className = "pptx-stage-viewport";

  const notesDrawer = document.createElement("div");
  notesDrawer.className = "pptx-notes-drawer hidden";

  mainCol.append(stageViewport, notesDrawer);
  root.append(sidebar, mainCol);
  bodySlot.append(root);

  // Determine natural slide dimensions by loading into a hidden previewer first
  const hostEl = document.createElement("div");
  hostEl.className = "pptx-render-host";
  stageViewport.append(hostEl);

  let viewMode: "slide" | "scroll" = "slide";
  let zoomMode: "fit" | number = "fit";
  let currentIndex = 0;
  let showOutline = false;
  let showNotes = false;
  let searchQuery = "";

  const previewer = initPptxPreview(hostEl, {
    width: 960,
    height: 540,
    mode: "slide",
  });

  const pptx = await previewer.load(buffer);
  const slideCount = Math.max(1, pptx.slides?.length ?? previewer.slideCount ?? 1);
  const slideWidth = Math.round(pptx.width || 960);
  const slideHeight = Math.round(pptx.height || 540);
  const metas = await metaPromise;

  // Ensure metas has an entry for every slide
  while (metas.length < slideCount) {
    metas.push({
      index: metas.length,
      title: `Slide ${metas.length + 1}`,
      text: "",
      notes: "",
    });
  }

  // Re-initialize previewer with exact slide aspect ratio
  previewer.destroy();
  hostEl.innerHTML = "";

  let activePreviewer = initPptxPreview(hostEl, {
    width: slideWidth,
    height: slideHeight,
    mode: "slide",
  });
  await activePreviewer.load(buffer);

  // Build toolbar controls
  const btnOutline = document.createElement("button");
  btnOutline.className = "tb-btn";
  btnOutline.title = "Toggle Slide Outline";
  btnOutline.textContent = "Slides";

  const navGroup = document.createElement("div");
  navGroup.className = "tb-group";

  const btnPrev = document.createElement("button");
  btnPrev.className = "tb-btn tb-icon-btn";
  btnPrev.title = "Previous slide (←)";
  btnPrev.textContent = "‹";

  const pageInput = document.createElement("input");
  pageInput.className = "tb-page-input";
  pageInput.type = "number";
  pageInput.min = "1";
  pageInput.max = String(slideCount);
  pageInput.value = "1";
  pageInput.title = "Jump to slide";

  const pageTotal = document.createElement("span");
  pageTotal.className = "tb-page-total";
  pageTotal.textContent = `/ ${slideCount}`;

  const btnNext = document.createElement("button");
  btnNext.className = "tb-btn tb-icon-btn";
  btnNext.title = "Next slide (→)";
  btnNext.textContent = "›";

  navGroup.append(btnPrev, pageInput, pageTotal, btnNext);

  const btnMode = document.createElement("button");
  btnMode.className = "tb-btn";
  btnMode.title = "Switch between Single Slide and Scroll All Slides";
  btnMode.textContent = "Scroll All";

  const zoomSelect = document.createElement("select");
  zoomSelect.className = "tb-select";
  zoomSelect.title = "Zoom";
  for (const [val, label] of [
    ["fit", "Fit"],
    ["0.6", "60%"],
    ["0.8", "80%"],
    ["1", "100%"],
    ["1.25", "125%"],
    ["1.5", "150%"],
    ["2", "200%"],
  ] as const) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = label;
    zoomSelect.append(opt);
  }

  const btnNotes = document.createElement("button");
  btnNotes.className = "tb-btn";
  btnNotes.title = "Toggle Speaker Notes";
  btnNotes.textContent = "Notes";

  const searchInput = document.createElement("input");
  searchInput.className = "tb-search";
  searchInput.type = "search";
  searchInput.placeholder = "Search slides…";

  toolbarSlot.append(btnOutline, navGroup, btnMode, zoomSelect, btnNotes, searchInput);

  // Render sidebar outline
  function renderOutline() {
    sidebar.classList.toggle("open", showOutline);
    sidebar.innerHTML = "";
    const header = document.createElement("div");
    header.className = "sidebar-header";
    header.textContent = searchQuery
      ? `Matches (${metas.filter(matchesQuery).length}/${slideCount})`
      : `Slides (${slideCount})`;
    sidebar.append(header);

    const list = document.createElement("div");
    list.className = "sidebar-list";
    const q = searchQuery.toLowerCase();

    for (const m of metas) {
      const isMatch = !q || matchesQuery(m);
      if (q && !isMatch) continue;
      const item = document.createElement("button");
      item.className = `outline-item ${m.index === currentIndex ? "active" : ""}`;
      item.innerHTML = `
        <span class="outline-num">${m.index + 1}</span>
        <span class="outline-title"></span>
        ${m.notes ? '<span class="outline-note-dot" title="Has speaker notes"></span>' : ""}
      `;
      (item.querySelector(".outline-title") as HTMLElement).textContent = m.title;
      item.onclick = () => goToSlide(m.index);
      list.append(item);
    }

    if (list.children.length === 0) {
      const empty = document.createElement("div");
      empty.className = "sidebar-empty";
      empty.textContent = "No matching slides";
      list.append(empty);
    }

    sidebar.append(list);
  }

  function matchesQuery(m: SlideMeta): boolean {
    if (!searchQuery) return true;
    const q = searchQuery.toLowerCase();
    return (
      m.title.toLowerCase().includes(q) ||
      m.text.toLowerCase().includes(q) ||
      m.notes.toLowerCase().includes(q)
    );
  }

  function renderNotes() {
    const meta = metas[currentIndex];
    const hasNotes = Boolean(meta?.notes);
    btnNotes.classList.toggle("has-indicator", hasNotes);
    btnNotes.classList.toggle("active", showNotes);
    notesDrawer.classList.toggle("hidden", !showNotes);
    if (!showNotes) return;

    notesDrawer.innerHTML = "";
    const hdr = document.createElement("div");
    hdr.className = "notes-header";
    hdr.textContent = `Speaker Notes — Slide ${currentIndex + 1}`;
    const body = document.createElement("div");
    body.className = "notes-body";
    body.textContent = hasNotes ? meta.notes : "No speaker notes for this slide.";
    notesDrawer.append(hdr, body);
  }

  function computeScale(): number {
    if (zoomMode !== "fit") return zoomMode;
    const padX = 32;
    const padY = 32;
    const availW = Math.max(240, stageViewport.clientWidth - padX);
    const availH = Math.max(200, stageViewport.clientHeight - padY);
    if (viewMode === "scroll") {
      return Math.min(1.5, availW / slideWidth);
    }
    return Math.min(1.8, availW / slideWidth, availH / slideHeight);
  }

  function applyScale() {
    const scale = computeScale();
    if (viewMode === "slide") {
      const frame = stageViewport.querySelector(".pptx-scale-box") as HTMLElement | null;
      if (frame) {
        frame.style.width = `${Math.round(slideWidth * scale)}px`;
        frame.style.height = `${Math.round(slideHeight * scale)}px`;
      }
      hostEl.style.width = `${slideWidth}px`;
      hostEl.style.height = `${slideHeight}px`;
      hostEl.style.transform = `scale(${scale})`;
      hostEl.style.transformOrigin = "top left";
    } else {
      const boxes = stageViewport.querySelectorAll<HTMLElement>(".pptx-scroll-slide-box");
      boxes.forEach((box) => {
        box.style.width = `${Math.round(slideWidth * scale)}px`;
        box.style.height = `${Math.round(slideHeight * scale)}px`;
        const inner = box.firstElementChild as HTMLElement | null;
        if (inner) {
          inner.style.transform = `scale(${scale})`;
          inner.style.transformOrigin = "top left";
        }
      });
    }
  }

  function mountSingleSlide(index: number) {
    currentIndex = Math.max(0, Math.min(slideCount - 1, index));
    stageViewport.classList.remove("scroll-mode");
    stageViewport.innerHTML = "";

    const scaleBox = document.createElement("div");
    scaleBox.className = "pptx-scale-box";
    scaleBox.append(hostEl);
    stageViewport.append(scaleBox);

    hostEl.innerHTML = "";
    activePreviewer.wrapper = hostEl;
    activePreviewer.htmlRender.wrapper = hostEl;
    activePreviewer.currentIndex = currentIndex;
    activePreviewer.htmlRender.renderSlide(currentIndex);

    // Clean any internal overflow/border injected by library wrapper
    const slideWrap = hostEl.querySelector<HTMLElement>(".pptx-preview-slide-wrapper");
    if (slideWrap) {
      slideWrap.style.margin = "0";
      slideWrap.style.boxShadow = "none";
    }

    pageInput.value = String(currentIndex + 1);
    btnPrev.disabled = currentIndex === 0;
    btnNext.disabled = currentIndex >= slideCount - 1;

    applyScale();
    renderOutline();
    renderNotes();
  }

  let scrollAbort = false;

  async function mountScrollDeck() {
    scrollAbort = false;
    stageViewport.classList.add("scroll-mode");
    stageViewport.innerHTML = "";

    const deck = document.createElement("div");
    deck.className = "pptx-scroll-deck";
    stageViewport.append(deck);

    // Render slides progressively so UI never blocks
    for (let i = 0; i < slideCount; i++) {
      if (scrollAbort || viewMode !== "scroll") return;

      const card = document.createElement("div");
      card.className = "pptx-scroll-card";
      card.dataset.slideIndex = String(i);

      const label = document.createElement("div");
      label.className = "pptx-scroll-label";
      label.textContent = `${i + 1} / ${slideCount}  ·  ${metas[i]?.title ?? ""}`;

      const box = document.createElement("div");
      box.className = "pptx-scroll-slide-box";

      const inner = document.createElement("div");
      inner.className = "pptx-scroll-slide-inner";
      inner.style.width = `${slideWidth}px`;
      inner.style.height = `${slideHeight}px`;

      activePreviewer.htmlRender.wrapper = inner;
      activePreviewer.htmlRender.renderSlide(i);

      box.append(inner);
      card.append(label, box);
      deck.append(card);

      applyScale();

      // Yield to event loop every 3 slides
      if (i % 3 === 2) {
        await new Promise((r) => setTimeout(r, 0));
      }
    }
  }

  function goToSlide(index: number) {
    const clamped = Math.max(0, Math.min(slideCount - 1, index));
    currentIndex = clamped;
    pageInput.value = String(clamped + 1);
    if (viewMode === "slide") {
      mountSingleSlide(clamped);
    } else {
      const target = stageViewport.querySelector<HTMLElement>(
        `.pptx-scroll-card[data-slide-index="${clamped}"]`,
      );
      target?.scrollIntoView({ behavior: "smooth", block: "start" });
      renderOutline();
      renderNotes();
    }
  }

  // Event listeners
  btnOutline.onclick = () => {
    showOutline = !showOutline;
    btnOutline.classList.toggle("active", showOutline);
    renderOutline();
    requestAnimationFrame(applyScale);
  };

  btnNotes.onclick = () => {
    showNotes = !showNotes;
    renderNotes();
    requestAnimationFrame(applyScale);
  };

  btnPrev.onclick = () => goToSlide(currentIndex - 1);
  btnNext.onclick = () => goToSlide(currentIndex + 1);

  pageInput.onchange = () => {
    const num = parseInt(pageInput.value, 10);
    if (!Number.isNaN(num)) goToSlide(num - 1);
  };

  btnMode.onclick = () => {
    if (viewMode === "slide") {
      viewMode = "scroll";
      btnMode.textContent = "Single Slide";
      btnMode.classList.add("active");
      void mountScrollDeck();
    } else {
      scrollAbort = true;
      viewMode = "slide";
      btnMode.textContent = "Scroll All";
      btnMode.classList.remove("active");
      mountSingleSlide(currentIndex);
    }
  };

  zoomSelect.onchange = () => {
    zoomMode = zoomSelect.value === "fit" ? "fit" : parseFloat(zoomSelect.value);
    applyScale();
  };

  searchInput.oninput = () => {
    searchQuery = searchInput.value.trim();
    if (searchQuery && !showOutline) {
      showOutline = true;
      btnOutline.classList.add("active");
    }
    renderOutline();
    if (searchQuery) {
      const firstMatch = metas.find(matchesQuery);
      if (firstMatch && firstMatch.index !== currentIndex) {
        goToSlide(firstMatch.index);
      }
    }
  };

  const onKeyDown = (e: KeyboardEvent) => {
    const tag = (e.target as HTMLElement)?.tagName;
    if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
    if (e.key === "ArrowRight" || e.key === "PageDown" || e.key === " ") {
      if (viewMode === "slide") {
        e.preventDefault();
        goToSlide(currentIndex + 1);
      }
    } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
      if (viewMode === "slide") {
        e.preventDefault();
        goToSlide(currentIndex - 1);
      }
    } else if (e.key === "Home") {
      e.preventDefault();
      goToSlide(0);
    } else if (e.key === "End") {
      e.preventDefault();
      goToSlide(slideCount - 1);
    }
  };
  window.addEventListener("keydown", onKeyDown);

  const resizeObserver = new ResizeObserver(() => {
    applyScale();
  });
  resizeObserver.observe(stageViewport);

  // Initial render
  mountSingleSlide(0);

  return {
    destroy() {
      scrollAbort = true;
      window.removeEventListener("keydown", onKeyDown);
      resizeObserver.disconnect();
      try {
        activePreviewer.destroy();
      } catch {
        // ignore
      }
    },
  };
}

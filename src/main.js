import { invoke } from "@tauri-apps/api/core";
import { renderAsync } from "docx-preview";
import JSZip from "jszip";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType } from "docx";
import PptxGenJS from "pptxgenjs";
import * as XLSX from "xlsx";
import { PDFDocument, rgb, degrees } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorker from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import { open, save } from "@tauri-apps/plugin-dialog";
import { readFile, writeFile } from "@tauri-apps/plugin-fs";
import { getMatches } from "@tauri-apps/plugin-cli";

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

// DOM Referansları
const tabsBar = document.getElementById("tabs-bar");
const fileNameInput = document.getElementById("file-name-input");
const workspace = document.getElementById("workspace");
const emptyState = document.getElementById("empty-state");
const wordView = document.getElementById("word-view");
const a4Page = document.getElementById("a4-page");
const pptView = document.getElementById("ppt-view");
const slideSidebar = document.getElementById("slide-sidebar");
const slideStage = document.getElementById("slide-stage");
const xlsxView = document.getElementById("xlsx-view");
const sheetTabs = document.getElementById("sheet-tabs");
const gridContainer = document.getElementById("grid-container");
const pdfView = document.getElementById("pdf-view");
const pdfPagesContainer = document.getElementById("pdf-pages-container");
const outlineSidebar = document.getElementById("outline-sidebar");
const outlineList = document.getElementById("outline-list");
const statusInfo = document.getElementById("status-info");
const wordCountEl = document.getElementById("word-count");
const zoomSlider = document.getElementById("zoom-slider");
const zoomLabel = document.getElementById("zoom-label");
const fallbackInput = document.getElementById("fallback-file-input");

// Çoklu Sekme Durumu
let openTabs = []; // { id, name, path, type, html, slides, currentSlide, workbook, activeSheet, pdfBytes }
let activeTabId = null;

function getActiveTab() {
  return openTabs.find((t) => t.id === activeTabId);
}

// Ribbon Sekme Geçişleri
document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
    document.querySelectorAll(".ribbon-content").forEach((c) => c.classList.add("hidden"));
    btn.classList.add("active");
    document.getElementById(`tab-${btn.dataset.tab}`).classList.remove("hidden");
  });
});

// Biçimlendirme Komutları
document.querySelectorAll("[data-cmd]").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.execCommand(btn.dataset.cmd, false, btn.dataset.val || null);
    syncActiveTabState();
  });
});

document.getElementById("font-family").addEventListener("change", (e) => document.execCommand("fontName", false, e.target.value));
document.getElementById("font-size").addEventListener("change", (e) => document.execCommand("fontSize", false, e.target.value));
document.getElementById("fore-color").addEventListener("input", (e) => document.execCommand("foreColor", false, e.target.value));
document.getElementById("hilite-color").addEventListener("input", (e) => document.execCommand("hiliteColor", false, e.target.value));
document.getElementById("undo-btn").addEventListener("click", () => document.execCommand("undo"));
document.getElementById("redo-btn").addEventListener("click", () => document.execCommand("redo"));

// Bul ve Değiştir
document.getElementById("replace-all-btn").addEventListener("click", () => {
  const findVal = document.getElementById("find-input").value;
  const repVal = document.getElementById("replace-input").value;
  const tab = getActiveTab();
  if (!findVal || !tab || tab.type !== "docx") return;
  a4Page.innerHTML = a4Page.innerHTML.split(findVal).join(repVal);
  syncActiveTabState();
  statusInfo.textContent = `"${findVal}" -> "${repVal}" değiştirildi`;
});

// Ekle Araçları
document.getElementById("insert-table-btn").addEventListener("click", () => {
  const tab = getActiveTab();
  if (!tab || tab.type !== "docx") return;
  const html = `<table><tr><th>Sütun 1</th><th>Sütun 2</th><th>Sütun 3</th></tr><tr><td>Hücre</td><td>Hücre</td><td>Hücre</td></tr><tr><td>Hücre</td><td>Hücre</td><td>Hücre</td></tr></table><p></p>`;
  document.execCommand("insertHTML", false, html);
  syncActiveTabState();
});

document.getElementById("insert-hr-btn").addEventListener("click", () => {
  if (getActiveTab()?.type === "docx") document.execCommand("insertHorizontalRule");
});

document.getElementById("insert-img-input").addEventListener("change", (e) => {
  const file = e.target.files[0];
  const tab = getActiveTab();
  if (!file || !tab) return;
  const reader = new FileReader();
  reader.onload = () => {
    if (tab.type === "docx") {
      document.execCommand("insertImage", false, reader.result);
      syncActiveTabState();
    } else if (tab.type === "pptx") {
      tab.slides[tab.currentSlide].images.push(reader.result);
      renderPptWorkspace(tab);
    }
  };
  reader.readAsDataURL(file);
});

// Görünüm Kontrolleri
document.getElementById("focus-mode-btn").addEventListener("click", () => {
  document.getElementById("ribbon-tabs").classList.toggle("hidden");
  document.getElementById("ribbon-panel").classList.toggle("hidden");
});

document.getElementById("toggle-outline-btn").addEventListener("click", () => {
  outlineSidebar.classList.toggle("hidden");
  updateOutline();
});

document.getElementById("toggle-ruler-btn").addEventListener("click", () => {
  document.getElementById("ruler-bar").classList.toggle("hidden");
});

document.getElementById("toggle-paper-theme").addEventListener("click", () => {
  a4Page.classList.toggle("dark-paper");
  a4Page.classList.toggle("light-paper");
});

function setZoom(val) {
  const clamped = Math.max(50, Math.min(180, val));
  zoomSlider.value = clamped;
  zoomLabel.textContent = `${clamped}%`;
  a4Page.style.transform = `scale(${clamped / 100})`;
}
zoomSlider.addEventListener("input", (e) => setZoom(parseInt(e.target.value, 10)));
document.getElementById("zoom-inc").addEventListener("click", () => setZoom(parseInt(zoomSlider.value, 10) + 10));
document.getElementById("zoom-dec").addEventListener("click", () => setZoom(parseInt(zoomSlider.value, 10) - 10));

// Yeni Sekme Oluşturucular
function createTab(tabData) {
  syncActiveTabState();
  const id = "tab_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6);
  const newTab = { id, ...tabData };
  openTabs.push(newTab);
  activateTab(id);
}

function createBlankDoc() {
  createTab({
    name: "Yeni_Belge.docx",
    path: null,
    type: "docx",
    html: "<h1>Belge Başlığı</h1><p>Buraya yazmaya başlayabilirsiniz...</p>",
  });
}

function createBlankPpt() {
  createTab({
    name: "Yeni_Sunum.pptx",
    path: null,
    type: "pptx",
    slides: [{ title: "Sunum Başlığı", body: "• Alt başlık veya içerik", images: [] }],
    currentSlide: 0,
  });
}

function createBlankXlsx() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["ID", "Ad", "Değer", "Durum"],
    ["1", "Örnek Kayıt", "100", "Aktif"],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Sayfa1");
  createTab({
    name: "Yeni_Tablo.xlsx",
    path: null,
    type: "xlsx",
    workbook: wb,
    activeSheet: "Sayfa1",
  });
}

document.getElementById("new-doc-btn").addEventListener("click", createBlankDoc);
document.getElementById("card-new-doc").addEventListener("click", createBlankDoc);
document.getElementById("new-ppt-btn").addEventListener("click", createBlankPpt);
document.getElementById("card-new-ppt").addEventListener("click", createBlankPpt);
document.getElementById("new-xlsx-btn").addEventListener("click", createBlankXlsx);
document.getElementById("card-new-xlsx").addEventListener("click", createBlankXlsx);

document.getElementById("add-slide-btn").addEventListener("click", () => {
  const tab = getActiveTab();
  if (!tab || tab.type !== "pptx") return;
  syncActiveTabState();
  tab.slides.splice(tab.currentSlide + 1, 0, { title: "Yeni Slayt", body: "• Madde ekle", images: [] });
  tab.currentSlide++;
  renderPptWorkspace(tab);
});

document.getElementById("add-row-btn").addEventListener("click", () => {
  const tab = getActiveTab();
  if (!tab || tab.type !== "xlsx") return;
  const ws = tab.workbook.Sheets[tab.activeSheet];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
  const cols = data[0]?.length || 4;
  data.push(new Array(cols).fill(""));
  tab.workbook.Sheets[tab.activeSheet] = XLSX.utils.aoa_to_sheet(data);
  renderXlsxWorkspace(tab);
});

// Native Dosya Açma (Tauri Dialog + FS)
async function openNativeDialog() {
  try {
    const selected = await open({
      multiple: false,
      filters: [{ name: "Ofis & PDF Belgeleri", extensions: ["docx", "pptx", "xlsx", "xls", "csv", "pdf", "txt", "md"] }],
    });
    if (selected) {
      await loadFileFromPath(selected);
    }
  } catch (err) {
    console.warn("Native dialog fallback:", err);
    fallbackInput.click();
  }
}

document.getElementById("open-native-btn").addEventListener("click", openNativeDialog);
document.getElementById("card-open").addEventListener("click", openNativeDialog);

fallbackInput.addEventListener("change", async (e) => {
  if (e.target.files.length > 0) {
    const file = e.target.files[0];
    const buf = new Uint8Array(await file.arrayBuffer());
    await processLoadedBuffer(buf, file.name, null);
  }
});

// Sürükle - Bırak
workspace.addEventListener("dragover", (e) => {
  e.preventDefault();
  workspace.classList.add("dragover");
});
workspace.addEventListener("dragleave", () => workspace.classList.remove("dragover"));
workspace.addEventListener("drop", async (e) => {
  e.preventDefault();
  workspace.classList.remove("dragover");
  if (e.dataTransfer.files.length > 0) {
    const file = e.dataTransfer.files[0];
    const buf = new Uint8Array(await file.arrayBuffer());
    await processLoadedBuffer(buf, file.name, file.path || null);
  }
});

async function loadFileFromPath(filePath) {
  const bytes = await readFile(filePath);
  const name = filePath.split(/[\\/]/).pop();
  await processLoadedBuffer(bytes, name, filePath);
}

async function processLoadedBuffer(uint8Bytes, name, path) {
  const ext = name.split(".").pop().toLowerCase();
  const buffer = uint8Bytes.buffer;

  if (ext === "docx") {
    const tempDiv = document.createElement("div");
    await renderAsync(buffer, tempDiv, null, { className: "docx", inWrapper: true, ignoreWidth: true, ignoreHeight: true });
    createTab({ name, path, type: "docx", html: tempDiv.innerHTML });
  } else if (ext === "pptx") {
    const slides = await parsePptxBuffer(buffer);
    createTab({ name, path, type: "pptx", slides, currentSlide: 0 });
  } else if (["xlsx", "xls", "csv"].includes(ext)) {
    const wb = XLSX.read(uint8Bytes, { type: "array" });
    createTab({ name, path, type: "xlsx", workbook: wb, activeSheet: wb.SheetNames[0] });
  } else if (ext === "pdf") {
    createTab({ name, path, type: "pdf", pdfBytes: uint8Bytes });
  } else {
    const text = new TextDecoder().decode(uint8Bytes);
    createTab({ name, path, type: "docx", html: `<pre>${escapeHtml(text)}</pre>` });
  }
}

// Sekme Yönetimi
function renderTabsBar() {
  tabsBar.innerHTML = openTabs
    .map(
      (t) => `
    <div class="doc-tab ${t.id === activeTabId ? "active" : ""}" data-id="${t.id}">
      <span>${escapeHtml(t.name)}</span>
      <button class="tab-close" data-close="${t.id}">×</button>
    </div>`
    )
    .join("");

  tabsBar.querySelectorAll(".doc-tab").forEach((el) => {
    el.addEventListener("click", (e) => {
      if (e.target.dataset.close) {
        closeTab(e.target.dataset.close);
      } else {
        syncActiveTabState();
        activateTab(el.dataset.id);
      }
    });
  });
}

function closeTab(id) {
  openTabs = openTabs.filter((t) => t.id !== id);
  if (openTabs.length === 0) {
    activeTabId = null;
    renderTabsBar();
    emptyState.classList.remove("hidden");
    wordView.classList.add("hidden");
    pptView.classList.add("hidden");
    xlsxView.classList.add("hidden");
    pdfView.classList.add("hidden");
    statusInfo.textContent = "Hazır";
    wordCountEl.textContent = "0 kelime";
  } else if (activeTabId === id) {
    activateTab(openTabs[openTabs.length - 1].id);
  } else {
    renderTabsBar();
  }
}

function syncActiveTabState() {
  const tab = getActiveTab();
  if (!tab) return;
  tab.name = fileNameInput.value.trim() || tab.name;
  if (tab.type === "docx") {
    tab.html = a4Page.innerHTML;
  } else if (tab.type === "pptx") {
    const t = document.getElementById("slide-title-edit");
    const b = document.getElementById("slide-body-edit");
    if (t && b && tab.slides[tab.currentSlide]) {
      tab.slides[tab.currentSlide].title = t.innerText;
      tab.slides[tab.currentSlide].body = b.innerText;
    }
  }
}

function activateTab(id) {
  activeTabId = id;
  const tab = getActiveTab();
  if (!tab) return;

  renderTabsBar();
  fileNameInput.value = tab.name;
  emptyState.classList.add("hidden");
  wordView.classList.add("hidden");
  pptView.classList.add("hidden");
  xlsxView.classList.add("hidden");
  pdfView.classList.add("hidden");

  if (tab.type === "docx") {
    wordView.classList.remove("hidden");
    a4Page.innerHTML = tab.html;
    updateWordCount();
    updateOutline();
    document.querySelector('.tab-btn[data-tab="home"]').click();
  } else if (tab.type === "pptx") {
    pptView.classList.remove("hidden");
    renderPptWorkspace(tab);
  } else if (tab.type === "xlsx") {
    xlsxView.classList.remove("hidden");
    renderXlsxWorkspace(tab);
  } else if (tab.type === "pdf") {
    pdfView.classList.remove("hidden");
    renderPdfWorkspace(tab);
    document.querySelector('.tab-btn[data-tab="pdf-tools"]').click();
  }
  statusInfo.textContent = tab.path ? tab.path : `${tab.name} (Kaydedilmedi)`;
}

// PPTX Parse & Render
async function parsePptxBuffer(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
    .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));
  const parser = new DOMParser();
  const slides = [];
  for (const path of slideFiles) {
    const doc = parser.parseFromString(await zip.files[path].async("text"), "application/xml");
    const paragraphs = Array.from(doc.getElementsByTagName("a:p"))
      .map((p) => Array.from(p.getElementsByTagName("a:t")).map((t) => t.textContent).join(""))
      .filter((t) => t.trim());
    const [title = "", ...rest] = paragraphs;
    slides.push({ title, body: rest.join("\n"), images: [] });
  }
  return slides.length ? slides : [{ title: "Slayt 1", body: "", images: [] }];
}

function renderPptWorkspace(tab) {
  slideSidebar.innerHTML = tab.slides
    .map(
      (s, idx) => `
    <div class="thumb-item ${idx === tab.currentSlide ? "active" : ""}" data-idx="${idx}">
      <div class="thumb-num">Slayt ${idx + 1}</div>
      <div>${escapeHtml(s.title || "Başlıksız")}</div>
    </div>`
    )
    .join("");

  slideSidebar.querySelectorAll(".thumb-item").forEach((el) => {
    el.addEventListener("click", () => {
      syncActiveTabState();
      tab.currentSlide = parseInt(el.dataset.idx, 10);
      renderPptWorkspace(tab);
    });
  });

  const s = tab.slides[tab.currentSlide];
  const imgs = s.images.map((src) => `<img src="${src}" style="max-height:190px;border-radius:6px;margin-right:8px;" />`).join("");
  slideStage.innerHTML = `
    <div id="slide-title-edit" class="slide-title-edit" contenteditable="true">${escapeHtml(s.title)}</div>
    <div id="slide-body-edit" class="slide-body-edit" contenteditable="true">${escapeHtml(s.body)}</div>
    <div>${imgs}</div>
  `;
  wordCountEl.textContent = `Slayt ${tab.currentSlide + 1} / ${tab.slides.length}`;
}

// EXCEL Render & Canlı Düzenleme
function renderXlsxWorkspace(tab) {
  sheetTabs.innerHTML = tab.workbook.SheetNames.map(
    (name) => `<button class="sheet-tab-btn ${name === tab.activeSheet ? "active" : ""}" data-sheet="${name}">${escapeHtml(name)}</button>`
  ).join("");

  sheetTabs.querySelectorAll(".sheet-tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      tab.activeSheet = btn.dataset.sheet;
      renderXlsxWorkspace(tab);
    });
  });

  const ws = tab.workbook.Sheets[tab.activeSheet];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
  const maxCols = Math.max(5, ...rows.map((r) => r.length));
  const rowCount = Math.max(15, rows.length);

  let html = `<table class="excel-table"><thead><tr><th>#</th>`;
  for (let c = 0; c < maxCols; c++) html += `<th>${String.fromCharCode(65 + c)}</th>`;
  html += `</tr></thead><tbody>`;

  for (let r = 0; r < rowCount; r++) {
    html += `<tr><th>${r + 1}</th>`;
    for (let c = 0; c < maxCols; c++) {
      const val = rows[r]?.[c] ?? "";
      html += `<td contenteditable="true" data-r="${r}" data-c="${c}">${escapeHtml(String(val))}</td>`;
    }
    html += `</tr>`;
  }
  html += `</tbody></table>`;
  gridContainer.innerHTML = html;

  gridContainer.querySelectorAll("td").forEach((td) => {
    td.addEventListener("input", () => {
      const r = parseInt(td.dataset.r, 10);
      const c = parseInt(td.dataset.c, 10);
      while (rows.length <= r) rows.push([]);
      rows[r][c] = td.innerText;
      tab.workbook.Sheets[tab.activeSheet] = XLSX.utils.aoa_to_sheet(rows);
    });
  });
  wordCountEl.textContent = `${rowCount} satır × ${maxCols} sütun`;
}

// PDF Render & Adobe Pro Araçları
async function renderPdfWorkspace(tab) {
  pdfPagesContainer.innerHTML = "<p style='color:#8e8e98'>PDF işleniyor...</p>";
  const pdf = await pdfjsLib.getDocument({ data: tab.pdfBytes.slice() }).promise;
  pdfPagesContainer.innerHTML = "";
  wordCountEl.textContent = `${pdf.numPages} sayfa`;

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({ scale: 1.35 });
    const wrapper = document.createElement("div");
    wrapper.className = "pdf-page-wrapper";
    wrapper.innerHTML = `<span class="pdf-page-badge">Sayfa ${i}</span>`;
    const canvas = document.createElement("canvas");
    canvas.className = "pdf-page-canvas";
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    wrapper.appendChild(canvas);
    pdfPagesContainer.appendChild(wrapper);
    await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
  }
}

document.getElementById("pdf-add-note-btn").addEventListener("click", async () => {
  const tab = getActiveTab();
  const note = document.getElementById("pdf-note-text").value.trim();
  const pageIdx = Math.max(0, parseInt(document.getElementById("pdf-page-num").value, 10) - 1);
  if (!tab || tab.type !== "pdf" || !note) return;

  const pdfDoc = await PDFDocument.load(tab.pdfBytes);
  const pages = pdfDoc.getPages();
  if (pages[pageIdx]) {
    const { height } = pages[pageIdx].getSize();
    pages[pageIdx].drawText(note, { x: 40, y: height - 50, size: 14, color: rgb(0.9, 0.1, 0.1) });
    tab.pdfBytes = await pdfDoc.save();
    await renderPdfWorkspace(tab);
    statusInfo.textContent = `Sayfa ${pageIdx + 1} üzerine not damgalandı`;
  }
});

document.getElementById("pdf-rotate-btn").addEventListener("click", async () => {
  const tab = getActiveTab();
  const pageIdx = Math.max(0, parseInt(document.getElementById("pdf-page-num").value, 10) - 1);
  if (!tab || tab.type !== "pdf") return;

  const pdfDoc = await PDFDocument.load(tab.pdfBytes);
  const pages = pdfDoc.getPages();
  if (pages[pageIdx]) {
    const currentRot = pages[pageIdx].getRotation().angle;
    pages[pageIdx].setRotation(degrees((currentRot + 90) % 360));
    tab.pdfBytes = await pdfDoc.save();
    await renderPdfWorkspace(tab);
  }
});

document.getElementById("pdf-del-page-btn").addEventListener("click", async () => {
  const tab = getActiveTab();
  const pageIdx = Math.max(0, parseInt(document.getElementById("pdf-page-num").value, 10) - 1);
  if (!tab || tab.type !== "pdf") return;

  const pdfDoc = await PDFDocument.load(tab.pdfBytes);
  if (pdfDoc.getPageCount() > 1 && pageIdx < pdfDoc.getPageCount()) {
    pdfDoc.removePage(pageIdx);
    tab.pdfBytes = await pdfDoc.save();
    await renderPdfWorkspace(tab);
  }
});

document.getElementById("pdf-merge-btn").addEventListener("click", async () => {
  const tab = getActiveTab();
  if (!tab || tab.type !== "pdf") return;
  const extraPath = await open({ filters: [{ name: "PDF", extensions: ["pdf"] }] });
  if (!extraPath) return;

  const basePdf = await PDFDocument.load(tab.pdfBytes);
  const extraPdf = await PDFDocument.load(await readFile(extraPath));
  const copiedPages = await basePdf.copyPages(extraPdf, extraPdf.getPageIndices());
  copiedPages.forEach((p) => basePdf.addPage(p));
  tab.pdfBytes = await basePdf.save();
  await renderPdfWorkspace(tab);
  statusInfo.textContent = "PDF dosyaları birleştirildi";
});

// Zengin HTML -> DOCX Serializer
async function serializeHtmlToDocx(containerEl) {
  const children = [];
  for (const node of Array.from(containerEl.childNodes)) {
    const text = node.textContent?.trim();
    if (!text && node.nodeName !== "TABLE") continue;

    if (node.nodeName === "H1") {
      children.push(new Paragraph({ text, heading: HeadingLevel.HEADING_1 }));
    } else if (node.nodeName === "H2") {
      children.push(new Paragraph({ text, heading: HeadingLevel.HEADING_2 }));
    } else if (node.nodeName === "H3") {
      children.push(new Paragraph({ text, heading: HeadingLevel.HEADING_3 }));
    } else if (node.nodeName === "TABLE") {
      const rows = Array.from(node.querySelectorAll("tr")).map(
        (tr) =>
          new TableRow({
            children: Array.from(tr.querySelectorAll("th, td")).map(
              (cell) =>
                new TableCell({
                  width: { size: 3000, type: WidthType.DXA },
                  children: [new Paragraph(cell.innerText.trim())],
                })
            ),
          })
      );
      if (rows.length > 0) children.push(new Table({ rows }));
    } else {
      const runs = [];
      node.childNodes.forEach((child) => {
        const t = child.textContent;
        if (!t) return;
        const isBold = child.nodeName === "B" || child.nodeName === "STRONG";
        const isItalic = child.nodeName === "I" || child.nodeName === "EM";
        runs.push(new TextRun({ text: t, bold: isBold, italics: isItalic }));
      });
      children.push(new Paragraph({ children: runs.length ? runs : [new TextRun(text)] }));
    }
  }
  const doc = new Document({ sections: [{ children: children.length ? children : [new Paragraph("")] }] });
  return new Uint8Array(await Packer.toBlob(doc).then((b) => b.arrayBuffer()));
}

// Native Kaydetme (Tauri FS + Dialog)
async function saveDocument(forceDialog = false) {
  const tab = getActiveTab();
  if (!tab) return;
  syncActiveTabState();

  let outBytes;
  if (tab.type === "docx") {
    outBytes = await serializeHtmlToDocx(a4Page);
  } else if (tab.type === "pptx") {
    const pptx = new PptxGenJS();
    pptx.layout = "LAYOUT_16x9";
    for (const s of tab.slides) {
      const slide = pptx.addSlide();
      slide.background = { color: "131317" };
      if (s.title) slide.addText(s.title, { x: 0.6, y: 0.5, w: "88%", h: 0.8, fontSize: 24, bold: true, color: "FFFFFF" });
      if (s.body) slide.addText(s.body, { x: 0.6, y: 1.5, w: "88%", h: 4.5, fontSize: 16, color: "E4E4E7", valign: "top" });
    }
    const ab = await pptx.write({ outputType: "arraybuffer" });
    outBytes = new Uint8Array(ab);
  } else if (tab.type === "xlsx") {
    const ab = XLSX.write(tab.workbook, { bookType: "xlsx", type: "array" });
    outBytes = new Uint8Array(ab);
  } else if (tab.type === "pdf") {
    outBytes = tab.pdfBytes;
  }

  let targetPath = tab.path;
  if (!targetPath || forceDialog) {
    targetPath = await save({ defaultPath: tab.name });
  }
  if (!targetPath) return;

  await writeFile(targetPath, outBytes);
  tab.path = targetPath;
  tab.name = targetPath.split(/[\\/]/).pop();
  fileNameInput.value = tab.name;
  renderTabsBar();
  statusInfo.textContent = `Kaydedildi: ${targetPath}`;
}

document.getElementById("save-btn").addEventListener("click", () => saveDocument(false));
document.getElementById("quick-save").addEventListener("click", () => saveDocument(false));
document.getElementById("save-as-btn").addEventListener("click", () => saveDocument(true));
document.getElementById("export-pdf-btn").addEventListener("click", () => window.print());

// Canlı Kelime Sayacı & İçindekiler
a4Page.addEventListener("input", () => {
  updateWordCount();
  updateOutline();
});

function updateWordCount() {
  const text = a4Page.innerText.trim();
  const words = text ? text.split(/\s+/).length : 0;
  wordCountEl.textContent = `${words} kelime | ${text.length} karakter`;
}

function updateOutline() {
  const headings = Array.from(a4Page.querySelectorAll("h1, h2, h3"));
  outlineList.innerHTML = headings.length
    ? headings.map((h, i) => `<div class="outline-item" data-h="${i}">${escapeHtml(h.innerText)}</div>`).join("")
    : `<div class="outline-item">Başlık bulunamadı</div>`;
  outlineList.querySelectorAll("[data-h]").forEach((item) => {
    item.addEventListener("click", () => headings[parseInt(item.dataset.h, 10)]?.scrollIntoView({ behavior: "smooth" }));
  });
}

// Kısayollar
document.getElementById("global-search").addEventListener("keydown", (e) => {
  if (e.key === "Enter" && e.target.value.trim()) window.find(e.target.value.trim());
});

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
    e.preventDefault();
    saveDocument(e.shiftKey);
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "o") {
    e.preventDefault();
    openNativeDialog();
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    document.getElementById("global-search").focus();
  }
});

// CLI Argümanı ile Dosya Açma (örn: feather-doc dosya.docx)
(async () => {
  try {
    const matches = await getMatches();
    const fileArg = matches.args?.file?.value;
    if (fileArg) await loadFileFromPath(fileArg);
  } catch (_) {}
})();

function escapeHtml(str) {
  return (str || "").replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
}

// Hızlı Notlar (Scratchpad - Ctrl+J)
const scratchpad = document.getElementById("scratchpad");
const scratchText = document.getElementById("scratchpad-text");
scratchText.value = localStorage.getItem("feather_doc_notes") || "";
scratchText.addEventListener("input", () => localStorage.setItem("feather_doc_notes", scratchText.value));

// Komut Paleti (Ctrl+K)
const cmdModal = document.getElementById("cmd-modal");
const cmdInput = document.getElementById("cmd-input");
const cmdList = document.getElementById("cmd-list");
const commands = [
  { name: "Dosya Aç (DOCX, PPTX, XLSX, PDF)", key: "Ctrl+O", fn: () => document.getElementById("open-native-btn").click() },
  { name: "Kaydet", key: "Ctrl+S", fn: () => document.getElementById("save-btn").click() },
  { name: "Farklı Kaydet", key: "Ctrl+Shift+S", fn: () => document.getElementById("save-as-btn").click() },
  { name: "Yeni Word Belgesi (.docx)", key: "", fn: () => document.getElementById("new-doc-btn").click() },
  { name: "Yeni Sunum (.pptx)", key: "", fn: () => document.getElementById("new-ppt-btn").click() },
  { name: "Yeni Tablo (.xlsx)", key: "", fn: () => document.getElementById("new-xlsx-btn").click() },
  { name: "Odak Modu (Şeritleri Gizle/Göster)", key: "", fn: () => document.getElementById("focus-mode-btn").click() },
  { name: "Hızlı Notlar Çekmecesi", key: "Ctrl+J", fn: () => scratchpad.classList.toggle("hidden") },
  { name: "Kağıt Rengini Değiştir (Koyu/Açık)", key: "", fn: () => document.getElementById("toggle-paper-theme").click() },
  { name: "PDF Olarak Yazdır / Dışa Aktar", key: "Ctrl+P", fn: () => window.print() }
];

function renderCommands(filter = "") {
  const filtered = commands.filter(c => c.name.toLowerCase().includes(filter.toLowerCase()));
  cmdList.innerHTML = filtered.map((c, i) => `<div data-ci="${i}"><span>${c.name}</span><span>${c.key}</span></div>`).join("");
  cmdList.querySelectorAll("[data-ci]").forEach(el => {
    el.addEventListener("click", () => {
      cmdModal.classList.add("hidden");
      filtered[parseInt(el.dataset.ci, 10)].fn();
    });
  });
}

cmdInput.addEventListener("input", () => renderCommands(cmdInput.value));
cmdModal.addEventListener("click", (e) => { if (e.target === cmdModal) cmdModal.classList.add("hidden"); });

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
    e.preventDefault();
    cmdModal.classList.toggle("hidden");
    if (!cmdModal.classList.contains("hidden")) {
      cmdInput.value = "";
      renderCommands();
      cmdInput.focus();
    }
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "j") {
    e.preventDefault();
    scratchpad.classList.toggle("hidden");
  }
});

(async () => {
  try {
    const startupPath = await invoke("get_startup_file");
    if (startupPath) await loadFileFromPath(startupPath);
  } catch (e) {
    console.error("Startup file error:", e);
  }
})();

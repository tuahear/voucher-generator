import {
  previewWorkbooks,
  processWorkbooks,
  type MergedPreview
} from "@voucher-generator/core";
import "./styles.css";

const app = document.querySelector<HTMLDivElement>("#app");
if (!app) {
  throw new Error("App root not found.");
}

app.innerHTML = `
  <section class="shell">
    <header class="topbar">
      <div>
        <p class="eyebrow">Excel Processor</p>
        <h1>Voucher Generator</h1>
      </div>
      <label class="file-picker">
        <input id="file-input" type="file" accept=".xlsx,.xlsm" multiple />
        <span>Browse Excel</span>
      </label>
    </header>

    <section class="workspace">
      <div class="panel upload-panel">
        <div class="drop-target" id="drop-target">
          <strong id="file-name">No files selected</strong>
          <span id="file-state">Ready</span>
        </div>
        <button id="process-button" type="button" disabled>Process</button>
        <ul id="file-list" class="file-list"></ul>
      </div>

      <div class="panel preview-panel">
        <div class="preview-header">
          <h2>Preview</h2>
          <span id="format-pill">Waiting</span>
        </div>
        <dl class="metrics">
          <div><dt>Files</dt><dd id="file-count">-</dd></div>
          <div><dt>Rows</dt><dd id="rows">-</dd></div>
          <div><dt>Date Range</dt><dd id="range">-</dd></div>
          <div><dt>Total</dt><dd id="total">-</dd></div>
          <div><dt>Missing Vendors</dt><dd id="missing-vendors">-</dd></div>
        </dl>
        <div id="warnings" class="warnings"></div>
      </div>
    </section>
  </section>
`;

interface SelectedFile {
  key: string;
  file: File;
  buffer: ArrayBuffer;
  url?: string;
}

const fileInput = byId<HTMLInputElement>("file-input");
const processButton = byId<HTMLButtonElement>("process-button");
const dropTarget = byId<HTMLDivElement>("drop-target");
const fileName = byId<HTMLElement>("file-name");
const fileState = byId<HTMLElement>("file-state");
const fileList = byId<HTMLUListElement>("file-list");

const selected: SelectedFile[] = [];
let lastPreview: MergedPreview | undefined;
let previewToken = 0;

fileInput.addEventListener("change", () => {
  void addFiles(fileInput.files);
  fileInput.value = "";
});

dropTarget.addEventListener("dragover", (event) => {
  event.preventDefault();
  dropTarget.classList.add("dragging");
});

dropTarget.addEventListener("dragleave", () => {
  dropTarget.classList.remove("dragging");
});

dropTarget.addEventListener("drop", (event) => {
  event.preventDefault();
  dropTarget.classList.remove("dragging");
  void addFiles(event.dataTransfer?.files);
});

processButton.addEventListener("click", () => {
  void processSelected();
});

fileList.addEventListener("click", (event) => {
  const target = event.target as HTMLElement;
  const open = target.closest<HTMLElement>(".file-open");
  if (open) {
    openFile(Number(open.dataset.index));
    return;
  }
  const remove = target.closest<HTMLElement>(".file-remove");
  if (remove) {
    removeFile(Number(remove.dataset.index));
  }
});

async function addFiles(list: FileList | null | undefined): Promise<void> {
  if (!list || list.length === 0) {
    return;
  }

  let added = false;
  for (const file of Array.from(list)) {
    const key = `${file.name}|${file.size}|${file.lastModified}`;
    if (selected.some((entry) => entry.key === key)) {
      continue; // ignore the same file when browsed again
    }
    const buffer = await file.arrayBuffer();
    selected.push({ key, file, buffer });
    added = true;
  }

  if (added) {
    await refresh();
  }
}

function removeFile(index: number): void {
  const entry = selected[index];
  if (!entry) {
    return;
  }
  if (entry.url) {
    URL.revokeObjectURL(entry.url);
  }
  selected.splice(index, 1);
  void refresh();
}

function openFile(index: number): void {
  const entry = selected[index];
  if (!entry) {
    return;
  }
  if (!entry.url) {
    entry.url = URL.createObjectURL(entry.file);
  }
  window.open(entry.url, "_blank", "noopener");
}

async function refresh(): Promise<void> {
  renderFileList();
  processButton.disabled = selected.length === 0;

  if (selected.length === 0) {
    lastPreview = undefined;
    fileName.textContent = "No files selected";
    fileState.textContent = "Ready";
    resetPreview();
    return;
  }

  fileName.textContent = `${selected.length} file${selected.length > 1 ? "s" : ""} selected`;
  fileState.textContent = "Detecting";

  const token = ++previewToken;
  try {
    const preview = await previewWorkbooks(
      selected.map((entry) => ({ buffer: entry.buffer, fileName: entry.file.name }))
    );
    if (token !== previewToken) {
      return; // a newer add/remove superseded this run
    }
    lastPreview = preview;
    renderPreview(preview);
    renderFileList();
    fileState.textContent = "Detected";
  } catch (error) {
    if (token !== previewToken) {
      return;
    }
    lastPreview = undefined;
    renderFileList();
    fileState.textContent = "Error";
    renderError(error);
  }
}

async function processSelected(): Promise<void> {
  if (selected.length === 0) {
    return;
  }

  processButton.disabled = true;
  fileState.textContent = "Processing";

  try {
    const result = await processWorkbooks(
      selected.map((entry) => ({ buffer: entry.buffer, fileName: entry.file.name }))
    );
    lastPreview = result.preview;
    renderPreview(result.preview);
    renderFileList();
    const blob = new Blob([result.outputBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
    downloadBlob(blob, outputFileName());
    fileState.textContent = "Downloaded";
  } catch (error) {
    fileState.textContent = "Error";
    renderError(error);
  } finally {
    processButton.disabled = selected.length === 0;
  }
}

function renderPreview(preview: MergedPreview): void {
  const formats = [...new Set(preview.files.map((file) => file.formatLabel))];
  byId("format-pill").textContent = formats.length ? formats.join(", ") : "Waiting";
  byId("file-count").textContent = preview.files.length.toLocaleString("en-US");
  byId("rows").textContent = preview.recordCount.toLocaleString("en-US");
  byId("range").textContent = preview.dateRange
    ? `${preview.dateRange.from} to ${preview.dateRange.to}`
    : "-";
  byId("total").textContent = money(preview.totalAmount);
  byId("missing-vendors").textContent = preview.missingVendorCount.toLocaleString("en-US");
  byId("warnings").innerHTML = "";
}

function renderFileList(): void {
  if (selected.length === 0) {
    fileList.innerHTML = "";
    return;
  }

  fileList.innerHTML = selected
    .map((entry, index) => {
      const summary = lastPreview?.files[index];
      const meta = summary
        ? `${escapeHtml(summary.formatLabel)} · ${summary.recordCount.toLocaleString("en-US")} rows`
        : "…";
      return `
        <li class="file-row">
          <button type="button" class="file-open" data-index="${index}" title="Open file">${escapeHtml(
            entry.file.name
          )}</button>
          <span class="file-meta">${meta}</span>
          <button type="button" class="file-remove" data-index="${index}" aria-label="Remove">×</button>
        </li>`;
    })
    .join("");
}

function resetPreview(): void {
  byId("format-pill").textContent = "Waiting";
  byId("file-count").textContent = "-";
  byId("rows").textContent = "-";
  byId("range").textContent = "-";
  byId("total").textContent = "-";
  byId("missing-vendors").textContent = "-";
  byId("warnings").innerHTML = "";
}

function renderError(error: unknown): void {
  const message = error instanceof Error ? error.message : String(error);
  byId<HTMLDivElement>("warnings").innerHTML = `<h3>Error</h3><p>${escapeHtml(message)}</p>`;
}

function byId<T extends HTMLElement = HTMLElement>(id: string): T {
  const element = document.getElementById(id);
  if (!element) {
    throw new Error(`Element #${id} not found.`);
  }
  return element as T;
}

function money(value: number): string {
  return new Intl.NumberFormat("th-TH", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(value);
}

function outputFileName(): string {
  if (selected.length === 1) {
    return `${selected[0]!.file.name.replace(/\.(xlsx|xlsm)$/i, "")}-voucher-output.xlsx`;
  }
  return "merged-voucher-output.xlsx";
}

function downloadBlob(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.style.display = "none";
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>"']/g, (char) => {
    const map: Record<string, string> = {
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#039;"
    };
    return map[char] ?? char;
  });
}

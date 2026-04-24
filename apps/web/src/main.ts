import {
  previewWorkbook,
  processWorkbook,
  type WorkbookPreview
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
        <input id="file-input" type="file" accept=".xlsx,.xlsm" />
        <span>Browse Excel</span>
      </label>
    </header>

    <section class="workspace">
      <div class="panel upload-panel">
        <div class="drop-target" id="drop-target">
          <strong id="file-name">No file selected</strong>
          <span id="file-state">Ready</span>
        </div>
        <button id="process-button" type="button" disabled>Process</button>
      </div>

      <div class="panel preview-panel">
        <div class="preview-header">
          <h2>Preview</h2>
          <span id="format-pill">Waiting</span>
        </div>
        <dl class="metrics">
          <div><dt>Sheets</dt><dd id="sheets">-</dd></div>
          <div><dt>Rows</dt><dd id="rows">-</dd></div>
          <div><dt>Date Range</dt><dd id="range">-</dd></div>
          <div><dt>Total</dt><dd id="total">-</dd></div>
          <div><dt>Missing Vendors</dt><dd id="missing-vendors">-</dd></div>
          <div><dt>Missing Prices</dt><dd id="missing-prices">-</dd></div>
        </dl>
        <div id="warnings" class="warnings"></div>
      </div>
    </section>
  </section>
`;

const fileInput = byId<HTMLInputElement>("file-input");
const processButton = byId<HTMLButtonElement>("process-button");
const dropTarget = byId<HTMLDivElement>("drop-target");
const fileName = byId<HTMLElement>("file-name");
const fileState = byId<HTMLElement>("file-state");

let selectedFile: File | undefined;
let selectedBuffer: ArrayBuffer | undefined;

fileInput.addEventListener("change", () => {
  void handleFile(fileInput.files?.[0]);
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
  void handleFile(event.dataTransfer?.files[0]);
});

processButton.addEventListener("click", () => {
  void processSelectedFile();
});

async function handleFile(file?: File): Promise<void> {
  resetPreview();
  selectedFile = file;
  selectedBuffer = undefined;
  processButton.disabled = true;

  if (!file) {
    fileName.textContent = "No file selected";
    fileState.textContent = "Ready";
    return;
  }

  fileName.textContent = file.name;
  fileState.textContent = "Detecting";

  try {
    selectedBuffer = await file.arrayBuffer();
    const preview = await previewWorkbook(selectedBuffer, { fileName: file.name });
    renderPreview(preview);
    fileState.textContent = "Detected";
    processButton.disabled = false;
  } catch (error) {
    fileState.textContent = "Error";
    renderError(error);
  }
}

async function processSelectedFile(): Promise<void> {
  if (!selectedFile || !selectedBuffer) {
    return;
  }

  processButton.disabled = true;
  fileState.textContent = "Processing";

  try {
    const result = await processWorkbook(selectedBuffer, { fileName: selectedFile.name });
    renderPreview(result.preview);
    const blob = new Blob([result.outputBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
    downloadBlob(blob, outputFileName(selectedFile.name));
    fileState.textContent = "Downloaded";
  } catch (error) {
    fileState.textContent = "Error";
    renderError(error);
  } finally {
    processButton.disabled = false;
  }
}

function renderPreview(preview: WorkbookPreview): void {
  byId("format-pill").textContent = preview.detection.formatLabel;
  byId("sheets").textContent = preview.detection.dataSheets.join(", ");
  byId("rows").textContent = preview.recordCount.toLocaleString("en-US");
  byId("range").textContent = preview.dateRange
    ? `${preview.dateRange.from} to ${preview.dateRange.to}`
    : "-";
  byId("total").textContent = money(preview.totalAmount);
  byId("missing-vendors").textContent = preview.missingVendorCount.toLocaleString("en-US");
  byId("missing-prices").textContent = preview.missingPriceCount.toLocaleString("en-US");

  const warnings = byId<HTMLDivElement>("warnings");
  const shownWarnings = preview.warnings.slice(0, 8);
  warnings.innerHTML = shownWarnings.length
    ? `<h3>Warnings</h3><ul>${shownWarnings
        .map((warning) => `<li>${escapeHtml(warning)}</li>`)
        .join("")}</ul>`
    : "";
}

function resetPreview(): void {
  byId("format-pill").textContent = "Waiting";
  byId("sheets").textContent = "-";
  byId("rows").textContent = "-";
  byId("range").textContent = "-";
  byId("total").textContent = "-";
  byId("missing-vendors").textContent = "-";
  byId("missing-prices").textContent = "-";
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

function outputFileName(inputName: string): string {
  return `${inputName.replace(/\.(xlsx|xlsm)$/i, "")}-voucher-output.xlsx`;
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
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

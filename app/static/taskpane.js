const MAX_CELLS = 10000;
const PREVIEW_ROWS = 5;

let loadedSelection = null;
let latestReportHtml = "";

const loadButton = document.getElementById("load-selection");
const analyzeButton = document.getElementById("analyze");
const downloadButton = document.getElementById("download");
const selectionMeta = document.getElementById("selection-meta");
const preview = document.getElementById("preview");
const promptInput = document.getElementById("prompt");
const statusMessage = document.getElementById("status");
const resultSection = document.getElementById("result-section");
const resultTitle = document.getElementById("result-title");
const resultContent = document.getElementById("result-content");

function setStatus(message, isError = false) {
  statusMessage.textContent = message;
  statusMessage.classList.toggle("error", isError);
}

function addCell(row, value, tagName) {
  const cell = document.createElement(tagName);
  cell.textContent = value == null ? "" : String(value);
  row.appendChild(cell);
}

function showPreview(headers, rows) {
  preview.replaceChildren();
  const table = document.createElement("table");
  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  headers.forEach((value) => addCell(headerRow, value, "th"));
  thead.appendChild(headerRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  rows.slice(0, PREVIEW_ROWS).forEach((values) => {
    const row = document.createElement("tr");
    values.forEach((value) => addCell(row, value, "td"));
    tbody.appendChild(row);
  });
  table.appendChild(tbody);
  preview.appendChild(table);
}

function renderResult(analysis) {
  resultTitle.textContent = analysis.title;
  resultContent.replaceChildren();

  const summaryHeading = document.createElement("h3");
  summaryHeading.textContent = "Summary";
  const summary = document.createElement("p");
  summary.textContent = analysis.summary;
  resultContent.append(summaryHeading, summary);

  appendList("Findings", analysis.findings);
  if (analysis.caveats.length) {
    appendList("Assumptions and caveats", analysis.caveats);
  }
  resultSection.hidden = false;
}

function appendList(title, items) {
  const heading = document.createElement("h3");
  heading.textContent = title;
  const list = document.createElement("ul");
  items.forEach((item) => {
    const entry = document.createElement("li");
    entry.textContent = item;
    list.appendChild(entry);
  });
  resultContent.append(heading, list);
}

async function loadSelection() {
  if (!globalThis.Excel || !globalThis.Office) {
    throw new Error("Open this page as an Excel add-in to load a workbook range.");
  }
  const selection = await Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "values"]);
    await context.sync();
    return { address: range.address, values: range.values };
  });

  if (!selection.values.length || !selection.values[0].length) {
    throw new Error("Select a non-empty range in Excel first.");
  }
  const columnCount = selection.values[0].length;
  if (selection.values.some((row) => row.length !== columnCount)) {
    throw new Error("The selected range has an inconsistent shape.");
  }
  if (selection.values.length * columnCount > MAX_CELLS) {
    throw new Error(`Select no more than ${MAX_CELLS.toLocaleString()} cells.`);
  }
  if (selection.values.length < 2) {
    throw new Error("Select a header row and at least one row of data.");
  }

  const headers = selection.values[0].map((value, index) => {
    const header = value == null ? "" : String(value).trim();
    return header || `Column ${index + 1}`;
  });
  const rows = selection.values.slice(1);
  loadedSelection = { headers, rows };
  analyzeButton.disabled = false;
  selectionMeta.textContent =
    `${selection.address} · ${rows.length.toLocaleString()} data rows · ` +
    `${headers.length.toLocaleString()} columns. Preview shows up to ${PREVIEW_ROWS} rows.`;
  showPreview(headers, rows);
  setStatus("Selection loaded. Review the preview before sending it for analysis.");
}

async function analyzeSelection() {
  if (!loadedSelection) {
    throw new Error("Load a selection before starting an analysis.");
  }
  const prompt = promptInput.value.trim();
  if (!prompt) {
    throw new Error("Enter a question for the analysis.");
  }

  analyzeButton.disabled = true;
  loadButton.disabled = true;
  setStatus("Analyzing the loaded range…");
  resultSection.hidden = true;
  try {
    const response = await fetch("/api/analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ prompt, ...loadedSelection }),
    });
    const body = await response.json();
    if (!response.ok) {
      throw new Error(body.detail || `Analysis failed (HTTP ${response.status}).`);
    }
    latestReportHtml = body.report_html;
    renderResult(body);
    setStatus("Analysis complete.");
  } finally {
    analyzeButton.disabled = false;
    loadButton.disabled = false;
  }
}

function downloadReport() {
  if (!latestReportHtml) {
    setStatus("There is no report to download yet.", true);
    return;
  }
  const file = new Blob([latestReportHtml], { type: "text/html;charset=utf-8" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(file);
  link.download = "excel-analysis.html";
  link.click();
  URL.revokeObjectURL(link.href);
}

loadButton.addEventListener("click", async () => {
  loadedSelection = null;
  analyzeButton.disabled = true;
  selectionMeta.textContent = "Loading selection…";
  preview.replaceChildren();
  loadButton.disabled = true;
  setStatus("Loading the selected range…");
  try {
    await loadSelection();
  } catch (error) {
    setStatus(error.message, true);
  } finally {
    loadButton.disabled = false;
  }
});

analyzeButton.addEventListener("click", async () => {
  try {
    await analyzeSelection();
  } catch (error) {
    setStatus(error.message, true);
  }
});

downloadButton.addEventListener("click", downloadReport);

if (globalThis.Office) {
  Office.onReady((info) => {
    if (info.host !== Office.HostType.Excel) {
      setStatus("This add-in is designed to run in Excel.", true);
    }
  });
} else {
  setStatus("Open this page in Excel to connect to workbook data.", true);
}

import { createWasmPaths, WorkerBrowserConverter } from "@matbee/libreoffice-converter/browser";
import "./style.css";

const xlsxBase64Input = document.querySelector("#xlsx-base64");
const fileInput = document.querySelector("#file-input");
const pdfBase64Output = document.querySelector("#pdf-base64");
const convertButton = document.querySelector("#convert-button");
const downloadButton = document.querySelector("#download-button");
const copyButton = document.querySelector("#copy-button");
const concurrencyInput = document.querySelector("#concurrency-input");
const concurrencyOutput = document.querySelector("#concurrency-output");
const queueSummary = document.querySelector("#queue-summary");
const queueList = document.querySelector("#queue-list");
const status = document.querySelector("#status");

const CONVERSION_TIMEOUT_MS = 5 * 60 * 1000;
const MAX_CONCURRENCY = 4;
let converter = null;
let busy = false;
let concurrency = 2;
let nextIndex = 1;
let lastSuccessfulName = "workbook.xlsx";
const queue = [];
const workerSlots = [];
const converters = new Set();
const compatibilitySlot = { converter: null, currentItem: null, activeConversion: null };

function getAvailableThreads() {
  const threads = navigator.hardwareConcurrency;
  return Number.isFinite(threads) && threads > 0 ? Math.floor(threads) : 1;
}

const availableThreads = getAvailableThreads();

function base64ToBytes(value) {
  const base64 = value.replace(/^data:[^,]*;base64,/i, "").replace(/\s/g, "");
  if (!base64 || !/^[\da-z+/]*={0,2}$/i.test(base64) || base64.length % 4 === 1) {
    throw new Error("Enter valid XLSX base64 data.");
  }

  let binary;
  try {
    binary = atob(base64);
  } catch {
    throw new Error("Enter valid XLSX base64 data.");
  }

  return Uint8Array.from(binary, (character) => character.charCodeAt(0));
}

function bytesToBase64(bytes) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
  }
  return btoa(binary);
}

function updateStatus(message, kind = "") {
  status.textContent = message;
  status.dataset.kind = kind;
}

function updateProgress(info, slot) {
  const progress = info.message || "Preparing converter…";
  const currentItem = slot?.currentItem;
  updateStatus(currentItem ? `[${currentItem.index}] ${progress}` : progress);
}

function updateQueueUi() {
  queueList.replaceChildren();
  for (const item of queue) {
    const row = document.createElement("li");
    row.dataset.kind = item.error ? "error" : "";
    const state = item.status === "completed"
      ? item.copied ? "Completed · copied" : "Completed"
      : item.status === "failed" ? `Failed: ${item.error}` : item.status === "converting" ? "Converting" : "Queued";
    row.textContent = `[${item.index}] ${item.name} — ${state}`;
    queueList.append(row);
  }

  const counts = {
    queued: queue.filter((item) => item.status === "queued").length,
    converting: queue.filter((item) => item.status === "converting").length,
    completed: queue.filter((item) => item.status === "completed").length,
    failed: queue.filter((item) => item.status === "failed").length,
    uncopied: queue.filter((item) => item.status === "completed" && !item.copied).length,
  };
  queueSummary.textContent = queue.length
    ? `${queue.length} total · ${counts.queued} queued · ${counts.converting} converting · ${counts.completed} completed · ${counts.failed} failed · ${counts.uncopied} not copied`
    : "No workbooks queued.";
  copyButton.disabled = counts.uncopied === 0;
  busy = counts.converting > 0;
}

function terminateWorker(instance) {
  // destroy() waits for a worker reply, which may never arrive after a failure.
  const worker = instance?.worker;
  if (worker instanceof Worker) worker.terminate();
}

function setSlotConverter(slot, instance) {
  slot.converter = instance;
  converters.add(instance);
  if (!converter) converter = instance;
}

function releaseSlotConverter(slot) {
  if (!slot.converter) return;
  const instance = slot.converter;
  terminateWorker(instance);
  converters.delete(instance);
  slot.converter = null;
  if (converter === instance) converter = converters.values().next().value || null;
}

async function ensureConverter(slot = compatibilitySlot) {
  if (!window.crossOriginIsolated || typeof SharedArrayBuffer === "undefined") {
    throw new Error("Browser security setup is not ready. Reload the page and try again.");
  }
  if (slot.converter) return slot.converter;

  const instance = new WorkerBrowserConverter({
    ...createWasmPaths(`${import.meta.env.BASE_URL}wasm/`),
    browserWorkerJs: `${import.meta.env.BASE_URL}browser.worker.js`,
    onProgress: (info) => updateProgress(info, slot),
    onError: (error) => {
      console.error("LibreOffice engine error:", error);
      if (slot.activeConversion?.converter === instance) slot.activeConversion.reject(error);
    },
  });
  setSlotConverter(slot, instance);

  let initializationTimeout;
  try {
    await Promise.race([
      instance.initialize(),
      new Promise((_, reject) => {
        initializationTimeout = window.setTimeout(
          () => reject(new Error("The converter engine took too long to load. Reload the page and try again.")),
          12 * 60 * 1000,
        );
      }),
    ]);
  } catch (error) {
    releaseSlotConverter(slot);
    throw error;
  } finally {
    window.clearTimeout(initializationTimeout);
  }

  return slot.converter;
}

async function convertItem(item, inputBytes, slot) {
  let conversionTimeout;
  const activeConverter = await ensureConverter(slot);
  updateStatus(`[${item.index}] Converting ${item.name}…`);
  let rejectWorkerError;
  const workerError = new Promise((_, reject) => {
    rejectWorkerError = reject;
  });
  slot.activeConversion = { converter: activeConverter, reject: rejectWorkerError };

  try {
    const result = await Promise.race([
      activeConverter.convert(inputBytes, { outputFormat: "pdf", inputFormat: "xlsx" }, item.name),
      workerError,
      new Promise((_, reject) => {
        conversionTimeout = window.setTimeout(() => {
          reject(new Error("Conversion timed out after 5 minutes. The worker was stopped."));
        }, CONVERSION_TIMEOUT_MS);
      }),
    ]);
    return bytesToBase64(result.data);
  } catch (error) {
    releaseSlotConverter(slot);
    throw error;
  } finally {
    slot.activeConversion = null;
    window.clearTimeout(conversionTimeout);
  }
}

async function runSlot(slot) {
  while (!slot.retire) {
    const item = queue.find((queuedItem) => queuedItem.status === "queued");
    if (!item) break;

    slot.currentItem = item;
    item.status = "converting";
    updateQueueUi();
    try {
      const inputBytes = item.file
        ? new Uint8Array(await item.file.arrayBuffer())
        : base64ToBytes(item.base64);
      item.pdfBase64 = await convertItem(item, inputBytes, slot);
      item.status = "completed";
      pdfBase64Output.value = item.pdfBase64;
      lastSuccessfulName = item.name.replace(/\.xlsx$/i, "") + ".pdf";
      downloadButton.disabled = false;
      updateStatus(`[${item.index}] ${item.name} converted.`);
      item.resolve?.(item.pdfBase64);
    } catch (error) {
      item.status = "failed";
      item.error = error instanceof Error ? error.message : "Conversion failed.";
      console.error(`XLSX to PDF conversion failed for queue item ${item.index}:`, error);
      updateStatus(`[${item.index}] ${item.name} failed: ${item.error}`, "error");
      item.reject?.(error);
    } finally {
      slot.currentItem = null;
      updateQueueUi();
    }
  }
}

function finishQueueIfIdle() {
  if (workerSlots.length || queue.some((item) => item.status === "queued" || item.status === "converting")) return;
  if (queue.some((item) => item.status === "completed")) {
    updateStatus("Queue processing complete. Copy new PDF base64s as JSON when ready.");
  } else if (queue.length) {
    updateStatus("Queue processing complete. No workbooks converted successfully.", "error");
  }
}

function startQueue() {
  for (let index = 0; index < workerSlots.length; index++) {
    workerSlots[index].retire = index >= concurrency;
  }

  const queuedCount = queue.filter((item) => item.status === "queued").length;
  while (workerSlots.length < concurrency && workerSlots.length < queuedCount) {
    const slot = { converter: null, currentItem: null, activeConversion: null, retire: false };
    workerSlots.push(slot);
    runSlot(slot).finally(() => {
      releaseSlotConverter(slot);
      const slotIndex = workerSlots.indexOf(slot);
      if (slotIndex !== -1) workerSlots.splice(slotIndex, 1);
      busy = workerSlots.length > 0;
      updateQueueUi();
      startQueue();
      finishQueueIfIdle();
    });
  }
  busy = workerSlots.length > 0;
}

function addQueueItem(item) {
  const queueItem = {
    index: nextIndex++,
    name: item.name,
    file: item.file,
    base64: item.base64,
    status: "queued",
    copied: false,
    resolve: item.resolve,
    reject: item.reject,
  };
  queue.push(queueItem);
  return queueItem;
}

function queuePastedWorkbooks() {
  const values = xlsxBase64Input.value.split(/\r?\n/).map((value) => value.trim()).filter(Boolean);
  if (!values.length) {
    updateStatus("Paste one or more XLSX base64 values, one per line.", "error");
    return;
  }

  values.forEach((base64, index) => {
    addQueueItem({ name: `Pasted workbook ${index + 1}.xlsx`, base64 });
  });
  xlsxBase64Input.value = "";
  updateQueueUi();
  updateStatus(`Queued ${values.length} pasted workbook${values.length === 1 ? "" : "s"}.`);
  startQueue();
}

function queueFiles(files) {
  const acceptedFiles = [];
  let skipped = 0;
  for (const file of files) {
    if (!/\.xlsx$/i.test(file.name) || file.size === 0) {
      skipped++;
      continue;
    }
    acceptedFiles.push(file);
  }

  for (const file of acceptedFiles) addQueueItem({ name: file.name, file });
  updateQueueUi();
  if (acceptedFiles.length) {
    const skippedMessage = skipped ? ` ${skipped} invalid or empty file(s) skipped.` : "";
    updateStatus(`Queued ${acceptedFiles.length} workbook${acceptedFiles.length === 1 ? "" : "s"}.${skippedMessage}`, skipped ? "error" : "");
    startQueue();
  } else {
    updateStatus(
      files.length ? "No valid, non-empty .xlsx files were selected." : "Choose one or more .xlsx files.",
      files.length ? "error" : "",
    );
  }
}

async function convertXlsxToPdf(value = xlsxBase64Input.value) {
  const base64 = value.trim();
  if (!base64) throw new Error("Paste XLSX base64 data before converting.");

  let resolveConversion;
  let rejectConversion;
  const result = new Promise((resolve, reject) => {
    resolveConversion = resolve;
    rejectConversion = reject;
  });
  const item = addQueueItem({
    name: "Pasted workbook.xlsx",
    base64,
    resolve: resolveConversion,
    reject: rejectConversion,
  });
  updateQueueUi();
  startQueue();
  return result;
}

function downloadPdf() {
  const pdfBase64 = pdfBase64Output.value;
  if (!pdfBase64) throw new Error("Convert an XLSX workbook before downloading.");

  const bytes = base64ToBytes(pdfBase64);
  const url = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
  const link = document.createElement("a");
  link.href = url;
  link.download = lastSuccessfulName;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

async function copyUncopiedResults() {
  const results = queue
    .filter((item) => item.status === "completed" && !item.copied)
    .map((item) => ({ index: item.index, base64: item.pdfBase64 }));
  if (!results.length) {
    updateStatus("There are no new PDF results to copy.");
    return;
  }
  if (!navigator.clipboard?.writeText) {
    updateStatus("Clipboard access is unavailable. Use a secure browser context and try again.", "error");
    return;
  }

  try {
    await navigator.clipboard.writeText(JSON.stringify(results));
    const copiedIndexes = new Set(results.map((result) => result.index));
    for (const item of queue) {
      if (copiedIndexes.has(item.index)) item.copied = true;
    }
    updateQueueUi();
    updateStatus(`Copied ${results.length} PDF result${results.length === 1 ? "" : "s"} as JSON.`);
  } catch (error) {
    console.error("Unable to copy PDF results:", error);
    updateStatus(error instanceof Error ? `Unable to copy results: ${error.message}` : "Unable to copy results.", "error");
  }
}

fileInput.addEventListener("change", () => {
  queueFiles(Array.from(fileInput.files || []));
  fileInput.value = "";
});

convertButton.addEventListener("click", queuePastedWorkbooks);
concurrencyInput.max = String(MAX_CONCURRENCY);
concurrency = Number(concurrencyInput.value);
concurrencyInput.addEventListener("input", () => {
  concurrency = Math.min(MAX_CONCURRENCY, Math.max(1, Number(concurrencyInput.value)));
  concurrencyOutput.value = String(concurrency);
  concurrencyOutput.textContent = String(concurrency);
  startQueue();
});
copyButton.addEventListener("click", () => {
  copyUncopiedResults();
});
downloadButton.addEventListener("click", () => {
  try {
    downloadPdf();
  } catch (error) {
    updateStatus(error instanceof Error ? error.message : "Unable to download PDF.", "error");
  }
});

const xlsxToPdf = {
  convert: convertXlsxToPdf,
  base64ToBytes,
  bytesToBase64,
  downloadPdf,
  ensureConverter,
  updateProgress,
  updateStatus,
  getAvailableThreads,
  availableThreads,
  elements: {
    xlsxBase64Input,
    fileInput,
    pdfBase64Output,
    convertButton,
    downloadButton,
    copyButton,
    concurrencyInput,
    concurrencyOutput,
    queueSummary,
    queueList,
    status,
  },
  get queue() {
    return queue;
  },
  get converter() {
    return converter;
  },
  get busy() {
    return busy;
  },
  get concurrency() {
    return concurrency;
  },
};

window.xlsxToPdf = xlsxToPdf;
window.convertXlsxToPdf = convertXlsxToPdf;
window.base64ToBytes = base64ToBytes;
window.bytesToBase64 = bytesToBase64;
window.downloadPdf = downloadPdf;
window.ensureConverter = ensureConverter;
window.updateProgress = updateProgress;
window.updateStatus = updateStatus;
window.getAvailableThreads = getAvailableThreads;
window.availableThreads = availableThreads;
window.xlsxBase64Input = xlsxBase64Input;
window.fileInput = fileInput;
window.pdfBase64Output = pdfBase64Output;
window.convertButton = convertButton;
window.downloadButton = downloadButton;
window.concurrencyInput = concurrencyInput;
window.statusElement = status;
Object.defineProperty(window, "converter", {
  configurable: true,
  get: () => converter,
});
Object.defineProperty(window, "busy", {
  configurable: true,
  get: () => busy,
});

updateQueueUi();
updateStatus(`Ready. ${availableThreads} thread${availableThreads === 1 ? "" : "s"} available.`);

window.addEventListener("beforeunload", () => {
  for (const activeConverter of converters) activeConverter.destroy();
});

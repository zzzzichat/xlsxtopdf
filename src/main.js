import { createWasmPaths, WorkerBrowserConverter } from "@matbee/libreoffice-converter/browser";
import "./style.css";

const xlsxBase64Input = document.querySelector("#xlsx-base64");
const fileInput = document.querySelector("#file-input");
const pdfBase64Output = document.querySelector("#pdf-base64");
const convertButton = document.querySelector("#convert-button");
const downloadButton = document.querySelector("#download-button");
const status = document.querySelector("#status");

const BASE64_QUERY_PARAM = "base64";
const CONVERSION_TIMEOUT_MS = 5 * 60 * 1000;
let converter = null;
let busy = false;
let activeConversion = null;

function updateBase64QueryParameter(value) {
  const url = new URL(window.location.href);
  if (value) {
    url.searchParams.set(BASE64_QUERY_PARAM, value);
  } else {
    url.searchParams.delete(BASE64_QUERY_PARAM);
  }
  if (url.href !== window.location.href) {
    window.history.replaceState(window.history.state, "", url);
  }
}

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

function updateProgress(info) {
  updateStatus(info.message || "Preparing converter…");
}

function terminateWorker(instance) {
  // destroy() waits for a worker reply, which may never arrive after a failure.
  const worker = instance?.worker;
  if (worker instanceof Worker) worker.terminate();
}

async function ensureConverter() {
  if (!window.crossOriginIsolated || typeof SharedArrayBuffer === "undefined") {
    throw new Error("Browser security setup is not ready. Reload the page and try again.");
  }
  if (converter) return converter;

  const instance = new WorkerBrowserConverter({
    ...createWasmPaths(`${import.meta.env.BASE_URL}wasm/`),
    browserWorkerJs: `${import.meta.env.BASE_URL}browser.worker.js`,
    onProgress: updateProgress,
    onError: (error) => {
      console.error("LibreOffice engine error:", error);
      if (activeConversion?.converter === instance) activeConversion.reject(error);
    },
  });
  converter = instance;

  let initializationTimeout;
  try {
    await Promise.race([
      converter.initialize(),
      new Promise((_, reject) => {
        initializationTimeout = window.setTimeout(
          () => reject(new Error("The converter engine took too long to load. Reload the page and try again.")),
          12 * 60 * 1000,
        );
      }),
    ]);
  } catch (error) {
    terminateWorker(converter);
    converter = null;
    throw error;
  } finally {
    window.clearTimeout(initializationTimeout);
  }

  return converter;
}

async function convertXlsxToPdf(value = xlsxBase64Input.value) {
  if (busy) throw new Error("A conversion is already in progress.");

  let inputBytes;
  try {
    inputBytes = base64ToBytes(value);
  } catch (error) {
    updateStatus(error.message, "error");
    throw error;
  }

  busy = true;
  convertButton.disabled = true;
  downloadButton.disabled = true;
  updateStatus("Starting the converter…");
  let conversionTimeout;

  try {
    const activeConverter = await ensureConverter();
    updateStatus("Converting workbook…");
    let rejectWorkerError;
    const workerError = new Promise((_, reject) => {
      rejectWorkerError = reject;
    });
    activeConversion = { converter: activeConverter, reject: rejectWorkerError };
    const result = await Promise.race([
      activeConverter.convert(inputBytes, { outputFormat: "pdf", inputFormat: "xlsx" }, "workbook.xlsx"),
      workerError,
      new Promise((_, reject) => {
        conversionTimeout = window.setTimeout(() => {
          reject(new Error("Conversion timed out after 5 minutes. The worker was stopped; please try again."));
        }, CONVERSION_TIMEOUT_MS);
      }),
    ]);
    const pdfBase64 = bytesToBase64(result.data);
    pdfBase64Output.value = pdfBase64;
    downloadButton.disabled = false;
    updateStatus("Conversion complete.");
    return pdfBase64;
  } catch (error) {
    console.error("XLSX to PDF conversion failed:", error);
    terminateWorker(converter);
    converter = null;
    updateStatus(error instanceof Error ? `Conversion failed: ${error.message}` : "Conversion failed.", "error");
    throw error;
  } finally {
    activeConversion = null;
    window.clearTimeout(conversionTimeout);
    busy = false;
    convertButton.disabled = false;
  }
}

function downloadPdf() {
  const pdfBase64 = pdfBase64Output.value;
  if (!pdfBase64) throw new Error("Convert an XLSX workbook before downloading.");

  const bytes = base64ToBytes(pdfBase64);
  const url = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
  const link = document.createElement("a");
  link.href = url;
  link.download = "workbook.pdf";
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

fileInput.addEventListener("change", async () => {
  const file = fileInput.files?.[0];
  if (!file) return;
  if (!/\.xlsx$/i.test(file.name)) {
    fileInput.value = "";
    updateStatus("Please choose an .xlsx workbook.", "error");
    return;
  }
  if (file.size === 0) {
    fileInput.value = "";
    updateStatus("That file is empty. Choose another workbook.", "error");
    return;
  }

  try {
    xlsxBase64Input.value = bytesToBase64(new Uint8Array(await file.arrayBuffer()));
    pdfBase64Output.value = "";
    downloadButton.disabled = true;
    updateStatus(`${file.name} loaded as base64.`);
  } catch (error) {
    updateStatus(error instanceof Error ? `Unable to read file: ${error.message}` : "Unable to read file.", "error");
  }
});

xlsxBase64Input.addEventListener("input", () => {
  pdfBase64Output.value = "";
  downloadButton.disabled = true;
  updateBase64QueryParameter(xlsxBase64Input.value);
});

convertButton.addEventListener("click", () => {
  convertXlsxToPdf().catch(() => {});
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
  elements: {
    xlsxBase64Input,
    fileInput,
    pdfBase64Output,
    convertButton,
    downloadButton,
    status,
  },
  get converter() {
    return converter;
  },
  get busy() {
    return busy;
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
window.xlsxBase64Input = xlsxBase64Input;
window.fileInput = fileInput;
window.pdfBase64Output = pdfBase64Output;
window.convertButton = convertButton;
window.downloadButton = downloadButton;
window.statusElement = status;
Object.defineProperty(window, "converter", {
  configurable: true,
  get: () => converter,
});
Object.defineProperty(window, "busy", {
  configurable: true,
  get: () => busy,
});

window.addEventListener("beforeunload", () => {
  converter?.destroy();
});

const initialBase64 = new URLSearchParams(window.location.search).get(BASE64_QUERY_PARAM);
if (initialBase64 !== null) {
  xlsxBase64Input.value = initialBase64.replace(/ /g, "+");
  convertXlsxToPdf(xlsxBase64Input.value).catch(() => {});
}

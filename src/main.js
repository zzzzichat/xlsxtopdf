import { createWasmPaths, WorkerBrowserConverter } from "@matbee/libreoffice-converter/browser";
import "./style.css";

const fileInput = document.querySelector("#file-input");
const dropArea = document.querySelector("#drop-area");
const dropTitle = document.querySelector("#drop-title");
const dropHint = document.querySelector("#drop-hint");
const selectedFile = document.querySelector("#selected-file");
const fileName = document.querySelector("#file-name");
const fileSize = document.querySelector("#file-size");
const convertButton = document.querySelector("#convert-button");
const removeFileButton = document.querySelector("#remove-file");
const progressTrack = document.querySelector("#progress-track");
const progress = document.querySelector("#progress");
const statusMessage = document.querySelector("#status-message");

let fileToConvert = null;
let converter = null;
let busy = false;

function setStatus(message, kind = "") {
  statusMessage.textContent = message;
  statusMessage.className = `status-message${kind ? ` ${kind}` : ""}`;
}

function formatBytes(bytes) {
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function chooseFile(file) {
  if (!file) return;
  if (!/\.xlsx$/i.test(file.name)) {
    fileInput.value = "";
    setStatus("Please choose an .xlsx workbook.", "error");
    return;
  }
  if (file.size === 0) {
    fileInput.value = "";
    setStatus("That file is empty. Choose another workbook.", "error");
    return;
  }

  fileToConvert = file;
  selectedFile.hidden = false;
  dropArea.classList.add("has-file");
  dropTitle.textContent = "File ready to convert";
  dropHint.textContent = "Choose a different file";
  fileName.textContent = file.name;
  fileSize.textContent = formatBytes(file.size);
  convertButton.disabled = busy;
  progressTrack.hidden = true;
  setStatus("Ready when you are.");
}

function clearFile() {
  if (busy) return;
  fileToConvert = null;
  fileInput.value = "";
  selectedFile.hidden = true;
  dropArea.classList.remove("has-file");
  dropTitle.textContent = "Drop your Excel file here";
  dropHint.innerHTML = 'or <span>browse files</span>';
  convertButton.disabled = true;
  progressTrack.hidden = true;
  setStatus("Choose an .xlsx file to get started.");
}

function updateProgress(info) {
  progressTrack.hidden = false;
  progress.value = info.percent ?? 0;
  setStatus(info.message || "Preparing converter…");
}

async function convertFile() {
  if (!fileToConvert || busy) return;

  if (!window.crossOriginIsolated || typeof SharedArrayBuffer === "undefined") {
    setStatus("The browser security setup is not ready. Reload the page, then try again.", "error");
    return;
  }

  busy = true;
  convertButton.disabled = true;
  removeFileButton.disabled = true;
  fileInput.disabled = true;
  progressTrack.hidden = false;
  progress.value = 0;
  setStatus("Starting the converter…");

  let initializationTimeout;
  try {
    if (!converter) {
      converter = new WorkerBrowserConverter({
        ...createWasmPaths(`${import.meta.env.BASE_URL}wasm/`),
        browserWorkerJs: `${import.meta.env.BASE_URL}browser.worker.js`,
        onProgress: updateProgress,
        onError: (error) => console.error("LibreOffice engine error:", error),
      });
      await Promise.race([
        converter.initialize(),
        new Promise((_, reject) => {
          initializationTimeout = window.setTimeout(
            () => reject(new Error("The converter engine took too long to load. Reload the page and try again.")),
            12 * 60 * 1000,
          );
        }),
      ]);
    }

    setStatus(`Converting ${fileToConvert.name}…`);
    const bytes = new Uint8Array(await fileToConvert.arrayBuffer());
    const result = await converter.convert(
      bytes,
      { outputFormat: "pdf", inputFormat: "xlsx" },
      fileToConvert.name,
    );
    const url = URL.createObjectURL(new Blob([result.data], { type: result.mimeType }));
    const download = document.createElement("a");
    download.href = url;
    download.download = result.filename;
    document.body.append(download);
    download.click();
    download.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 60_000);
    progress.value = 100;
    setStatus(`Done — ${result.filename} has been downloaded.`, "success");
  } catch (error) {
    console.error("XLSX to PDF conversion failed:", error);
    if (converter) {
      await converter.destroy().catch(() => {});
      converter = null;
    }
    setStatus(error instanceof Error ? `Conversion failed: ${error.message}` : "Conversion failed. Please try again.", "error");
  } finally {
    window.clearTimeout(initializationTimeout);
    busy = false;
    convertButton.disabled = !fileToConvert;
    removeFileButton.disabled = false;
    fileInput.disabled = false;
  }
}

fileInput.addEventListener("change", (event) => chooseFile(event.target.files?.[0]));
convertButton.addEventListener("click", convertFile);
removeFileButton.addEventListener("click", clearFile);

for (const eventName of ["dragenter", "dragover"]) {
  dropArea.addEventListener(eventName, (event) => {
    event.preventDefault();
    if (!busy) dropArea.classList.add("dragging");
  });
}
for (const eventName of ["dragleave", "drop"]) {
  dropArea.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropArea.classList.remove("dragging");
  });
}
dropArea.addEventListener("drop", (event) => {
  if (!busy) chooseFile(event.dataTransfer?.files?.[0]);
});

window.addEventListener("beforeunload", () => {
  converter?.destroy();
});

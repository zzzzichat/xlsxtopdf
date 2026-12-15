import { mkdir, readdir, copyFile } from "node:fs/promises";
import { join, resolve } from "node:path";

const root = process.cwd();
const output = resolve(root, "dist");
const packageRoot = resolve(root, "node_modules/@matbee/libreoffice-converter");
const wasmOutput = join(output, "wasm");
const coiScript = resolve(root, "node_modules/coi-serviceworker/coi-serviceworker.js");

if (process.argv.includes("--coi-only")) {
  const publicDir = resolve(root, "public");
  await mkdir(publicDir, { recursive: true });
  await copyFile(coiScript, join(publicDir, "coi-serviceworker.js"));
  process.exit(0);
}

await mkdir(wasmOutput, { recursive: true });

for (const filename of [
  "soffice.js",
  "soffice.wasm",
  "soffice.data",
  "soffice.worker.js",
]) {
  await copyFile(join(packageRoot, "wasm", filename), join(wasmOutput, filename));
}

const converterFiles = await readdir(join(packageRoot, "dist"));
const workerFilename = converterFiles.find((filename) =>
  /^browser\.worker(?:\.global)?\.js$/.test(filename),
);
if (!workerFilename) {
  throw new Error("Could not find the converter's browser worker in its dist folder.");
}
await copyFile(join(packageRoot, "dist", workerFilename), join(output, "browser.worker.js"));
await copyFile(coiScript, join(output, "coi-serviceworker.js"));

console.log("Copied LibreOffice WASM, browser worker, and COI service worker into dist.");

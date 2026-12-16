import { mkdir, readdir, copyFile, readFile, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";

const root = process.cwd();
const output = resolve(root, "dist");
const packageRoot = resolve(root, "node_modules/@matbee/libreoffice-converter");
const wasmOutput = join(output, "wasm");
const coiScript = resolve(root, "node_modules/coi-serviceworker/coi-serviceworker.js");

function replaceExactlyOnce(source, target, replacement, description) {
  const index = source.indexOf(target);
  if (index < 0 || source.indexOf(target, index + target.length) >= 0) {
    throw new Error(`Could not uniquely locate ${description}.`);
  }
  return `${source.slice(0, index)}${replacement}${source.slice(index + target.length)}`;
}

async function copyCoiScript(destination) {
  const indexHtml = await readFile(resolve(root, "index.html"), "utf8");
  const policy = indexHtml.match(/<meta\s+http-equiv="Content-Security-Policy"\s+content="([^"]+)"/s)?.[1];
  if (!policy) {
    throw new Error("Could not find the Content Security Policy in index.html.");
  }
  const workerPolicy = replaceExactlyOnce(
    policy,
    "script-src 'self' 'wasm-unsafe-eval'",
    "script-src 'self' 'unsafe-eval' 'wasm-unsafe-eval'",
    "the worker script policy",
  );

  let script = await readFile(coiScript, "utf8");
  script = replaceExactlyOnce(
    script,
    "const newHeaders = new Headers(response.headers);",
    `const newHeaders = new Headers(response.headers);\n                    const contentSecurityPolicy = r.destination === "worker" ? ${JSON.stringify(workerPolicy)} : ${JSON.stringify(policy)};\n                    newHeaders.set("Content-Security-Policy", contentSecurityPolicy);`,
    "the COI service worker response headers",
  );
  await mkdir(dirname(destination), { recursive: true });
  await writeFile(destination, script);
}

if (process.argv.includes("--coi-only")) {
  await copyCoiScript(resolve(root, "public/coi-serviceworker.js"));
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

const wasmLoaderPath = join(wasmOutput, "soffice.js");
let wasmLoader = await readFile(wasmLoaderPath, "utf8");
wasmLoader = replaceExactlyOnce(
  wasmLoader,
  "var pthreadPoolSize=4;",
  "var pthreadPoolSize=8;",
  "the default pthread pool size",
);
await writeFile(wasmLoaderPath, wasmLoader);

const converterFiles = await readdir(join(packageRoot, "dist"));
const workerFilename = converterFiles.find((filename) =>
  /^browser\.worker(?:\.global)?\.js$/.test(filename),
);
if (!workerFilename) {
  throw new Error("Could not find the converter's browser worker in its dist folder.");
}
const browserWorkerPath = join(output, "browser.worker.js");
await copyFile(join(packageRoot, "dist", workerFilename), browserWorkerPath);
let browserWorker = await readFile(browserWorkerPath, "utf8");
browserWorker = replaceExactlyOnce(
  browserWorker,
  "self.Module={mainScriptUrlOrBlob:e,locateFile:",
  "self.Module={mainScriptUrlOrBlob:e,noInitialRun:!0,locateFile:",
  "the browser worker's Module configuration",
);
await writeFile(browserWorkerPath, browserWorker);
await copyCoiScript(join(output, "coi-serviceworker.js"));

console.log("Copied and patched LibreOffice runtime assets and COI service worker into dist.");

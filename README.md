# Sheet to PDF

A small, static XLSX-to-PDF converter for GitHub Pages. It uses
[`@matbee/libreoffice-converter`](https://www.npmjs.com/package/@matbee/libreoffice-converter)
in a browser worker and
[`coi-serviceworker`](https://github.com/gzuidhof/coi-serviceworker) to enable
the cross-origin isolation required by the WebAssembly runtime.

Files are converted locally in the browser; this site does not upload them.
The LibreOffice WebAssembly engine is large (roughly 240 MB) and downloads the
first time a visitor converts a file. Browsers cache the runtime after download.

Paste one XLSX base64 value per line or choose multiple local `.xlsx` files.
Workbooks are queued and converted in the browser with the concurrency set by
the slider (one to four workers). The queue shows the 1-based index and status
of each workbook; the most recent PDF base64 appears in the output box and can
be downloaded. Use **Copy new PDF base64s as JSON** at
any time to copy completed results that have not been copied yet. The copied
value is a JSON array of objects with `index` and `base64` fields. A result is
marked copied only after the clipboard write succeeds. Failed conversions do not
stop the remaining queue. Conversions that do not finish within five minutes are
stopped and the converter restarts automatically for the next workbook.
Each concurrent conversion uses a separate worker and adds CPU and memory load.

The page exposes its controls and helpers through `window.xlsxToPdf`, including
`window.xlsxToPdf.convert(base64)`, `base64ToBytes`, `bytesToBase64`,
`downloadPdf`, and the `elements` object. The main helpers and controls are also
available as direct `window` properties.

## Run locally

Requires Node.js 22 or newer.

```sh
npm ci
npm run dev
```

To create and preview the production build:

```sh
npm run build
npm run preview
```

The build copies the converter's WebAssembly runtime and browser worker into
`dist` and applies browser deadlock workarounds for the pinned converter
version; do not commit those generated files to the repository.

## Deploy to GitHub Pages

Push to the `main` branch to run `.github/workflows/deploy.yml`. In the
repository's **Settings → Pages**, set the build and deployment source to
**GitHub Actions**. The workflow derives the Pages base path from the
repository name, so it works for project pages as well as a root site.

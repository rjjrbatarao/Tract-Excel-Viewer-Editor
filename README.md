# Tract — Excel viewer & editor

A React + TypeScript + Vite application for opening `.xlsx` workbooks, viewing their sheets with Univer, and programmatically changing cells with xlsx-populate. File processing runs entirely in the browser; there is no file-upload API, conversion server, or account requirement.

## Run locally

Requires Node.js 22+ and npm.

```sh
npm ci
npm run dev
```

Open the Vite URL. For a production build:

```sh
npm run build
npm run preview
```

The dev server binds to `0.0.0.0:5173` and accepts proxied preview hosts. For deployment, serve `dist/` with any static web server. No environment variables or cloud services are required.

## Use

1. Open or drag in a `.xlsx` file (up to 25 MB), or choose **Try an example**.
2. Explore the read-only Univer preview and its worksheet tabs.
3. Choose a worksheet, cell address, and value type in the **Cell editor**.
4. Apply the update. The preview refreshes from the edited workbook.
5. Download a new `*-edited.xlsx` file. The original disk file is never overwritten.

Supported update types: number, text, boolean, formula, and clear. Addresses are validated against Excel's A1–XFD1048576 bounds. Session history shows recent updates. Workbooks remain in memory only and are lost on reload; download before leaving.

## Architecture

- `src/main.tsx`: React application, read-only Univer lifecycle, workbook import, typed cell editor, example workbook, and download flow.
- `src/style.css`: responsive workspace UI; app element styles exclude Univer's internal DOM.
- `tests/smoke.mjs`: real Chromium smoke test including render, numeric/text edits, clear, invalid address validation, re-import, and checking downloaded workbook values/formulas.
- **@univerjs/presets + @univerjs/preset-sheets-core**: React integration with a dedicated child container and deferred microtask disposal, compatible with React StrictMode.
- **@mertdeveci55/univer-import-export**: client-side XLSX → Univer snapshot conversion. Version 0.2.1 exports `LuckyExcel` as its default export. Its ESM bundle imports `xlsx`, so that dependency is explicitly installed.
- **xlsx-populate**: authoritative workbook editing and export. The browser no-encryption bundle is imported explicitly; no Node polyfills are needed. Edits operate on a copy and are installed only after snapshot conversion succeeds.
- **@univerjs/core** is explicitly aligned to the presets' 0.10.14 release to prevent duplicate incompatible core instances from broad peer dependency resolution.

### Programmatic cell edits

The UI follows this browser-side pattern (no arbitrary code evaluation):

```ts
import XlsxPopulate from 'xlsx-populate/browser/xlsx-populate-no-encryption.min.js';

const workbook = await XlsxPopulate.fromDataAsync(await file.arrayBuffer());
workbook.sheet('Sheet1').cell('B2').value(1250);
workbook.sheet('Sheet1').cell('C2').formula('B2*1.12');
const editedBlob = await workbook.outputAsync({ type: 'blob' });
// Convert editedBlob to a new Univer snapshot for display,
// or download it with URL.createObjectURL(editedBlob).
```

Export uses xlsx-populate rather than converting the Univer snapshot back to XLSX, reducing unnecessary changes to the source workbook. Direct grid editing is intentionally disabled so every exported update goes through xlsx-populate.

## Testing

With the app running on port 5173:

```sh
npm run test:smoke
```

The smoke test uses Playwright with the npm-packaged `@sparticuz/chromium` binary by default. On hosts without its system libraries, install Chromium's required libraries, or set `CHROMIUM_PATH` to a compatible installed Chrome/Chromium executable. Test artifacts and downloads are temporary and not committed.

## Limitations and security

- Supports ordinary, unencrypted `.xlsx` only, not `.xls`, `.xlsm`, or password-protected workbooks.
- xlsx-populate writes formulas but does not calculate them. Univer can calculate supported formulas in the preview; Excel should recalculate on opening the download. Calculated preview results are not written back as cached values.
- The community converter and core viewer are not a complete Excel implementation. Complex charts, images, pivots, validation, conditional formatting, and other advanced features may not render faithfully. Test round-trips on representative files and keep backups; preservation of every workbook feature is not guaranteed.
- Each update serializes the workbook and rebuilds the preview, resetting its viewport. Very large/complex workbooks may be slow or exhaust browser memory despite the compressed file size limit.
- No telemetry or remote fonts are included. Client-side processing does not mean untrusted spreadsheets are safe to parse. Use trusted input and review dependencies before production deployment.
- `npm audit --omit=dev` currently reports **101 advisories (91 high, 10 moderate)** across the requested libraries and their dependency trees, including legacy spreadsheet dependencies. The production build also warns about `eval` inside the converter's ExcelJS dependency and its large bundle. These are upstream risks, not resolved by running locally. No breaking forced audit upgrades have been applied.

## References

- https://docs.univer.ai/guides/sheets/getting-started/integrations/react
- https://github.com/dtjohnson/xlsx-populate
- https://www.npmjs.com/package/@mertdeveci55/univer-import-export

### Import recovery

If the community converter rejects a workbook (including its `undefined (reading '1')` parsing error), import retries with a SheetJS values/formulas/merged-cells preview. A **Basic preview · formatting may differ** label identifies this mode. Export still comes from the original xlsx-populate workbook, not the reduced preview. The smoke test forces the converter exception to verify recovery. This fallback cannot recover files that xlsx-populate itself cannot open; a representative sanitized workbook is needed to diagnose those cases.

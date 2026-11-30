# docxport

Convert DOC and DOCX files to HTML, Markdown, plain text, PDF, or a resolved DOCX entirely in the browser. Binary DOC inputs are projected to DOCX before export; fidelity varies by structure. `exportDoc` writes a binary DOC with feature-dependent structure and formatting support. The package also exposes document inspection and field resolution through a .NET WebAssembly runtime.

## Install

```bash
npm install docxport
```

The package is browser-only. Do not initialize it during server-side rendering.

## Vite, React, and Vue

.NET uses a directory of runtime assets rather than a single WASM file. Copy those assets into the application's public directory before building:

```json
{
  "scripts": {
    "copy:docxport": "docxport-copy-assets public/docxport",
    "build": "npm run copy:docxport && vite build",
    "dev": "npm run copy:docxport && vite"
  }
}
```

Initialize the package from browser code using the matching public URL:

```ts
import { createDocxport } from "docxport";

const assetBaseUrl = new URL(
  `${import.meta.env.BASE_URL}docxport/`,
  window.location.origin
);
const docxport = await createDocxport({ assetBaseUrl });

const html = await docxport.export(docxBytes, {
  format: "html",
  preset: "rich",
  fields: { mode: "cache" },
  onProgress(progress) {
    console.log(progress.phase, progress.percentage);
  }
});
```

The `import.meta.env.BASE_URL` form works when a Vite application is deployed below a nested URL. In React, call this from a client component or an effect or event handler. In Vue, call it from browser-side setup or an event handler.

## Other build systems

Run `docxport-copy-assets <static-directory>/docxport` after installing dependencies and before the application build. Configure the application to serve that directory at `/docxport/`, then pass that URL as `assetBaseUrl`.

The server must:

- Serve all files under `_framework` without renaming them.
- Serve `.wasm` files as `application/wasm`.
- Use HTTP or HTTPS; browser runtimes cannot load from `file://` URLs.

The default asset location is relative to the installed ESM loader and is useful for direct unbundled imports. Bundled production applications should use the explicit copy command and `assetBaseUrl`.

## API

```ts
const docxport = await createDocxport({ assetBaseUrl: "/docxport/" });
const info = await docxport.inspect(docxBytes); // DOC and DOCX are supported
const markdown = await docxport.export(docxBytes, {
  format: "markdown",
  preset: "plain",
  markdown: { mathOutputFormat: "latex", emitMathDelimiters: true, mathDelimiterStyle: "auto" }
});
const resolvedBytes = await docxport.resolveDocx(docxBytes, {
  fields: { mode: "evaluate", variables: { Customer: "Ada" } }
});
const simplified = await docxport.simplifyDocx(docxBytes, { removeProofErrors: true });
// simplified.documentBytes: Uint8Array; simplified.report: structural change counts.
const projectedBytes = await docxport.projectDocx(docBytes);
const plainDocBytes = await docxport.exportDoc(docxBytes);
// Supply OpenType bytes because the browser does not expose installed font files.
docxport.registerPdfFont("Noto Sans", await (await fetch("/fonts/NotoSans-Regular.ttf")).arrayBuffer());
const pdfBytes = await docxport.exportPdf(docxBytes, { pdfFontFamily: "Noto Sans" });
const editedDocBytes = await docxport.editDocEnvelope(plainDocBytes, [{
  operation: "set",
  envelope: {
    subject: "Report",
    to: [{ address: "client@example.com" }],
    attachments: [{ fileName: "report.pdf", content: pdfBytes }]
  }
}]);

const mathml = await docxport.convertOmml(ommlXml, "mathml");
const latex = await docxport.convertOmml(ommlXml, "latex");
```

Standalone OMML conversion also supports `html`, `unicodemath`, and `text`.
`simplifyDocx` accepts DOCX only and preserves the input package while consolidating eligible ordinary runs/text. It does not evaluate fields. Run/text consolidation defaults on; `removeProofErrors`, `removeNoProof`, `removeRsidInfo`, and `removeGoBackBookmark` default off. `_GoBack` removal deletes only complete, unambiguous bookmark pairs and reports `goBackBookmarksRemoved`; it loses the saved editing-position target. RSID removal discards editing-session comparison/merge metadata without accepting tracked revisions. Unsupported attributes/properties and ambiguous whitespace remain untouched. It is not a universal pixel-identical rendering guarantee. `resolveDocx` additionally accepts a `simplification` options object, separately from its `fields` policy. See the repository's `docs/docx-simplification.md` for full scope and limits.
DOCX export accepts `mathOutputFormat` (`mathml`, `latex`, `unicodemath`,
`text`, or `none`) in the HTML, Markdown, and text option groups. Defaults are
MathML for HTML, LaTeX for Markdown, and readable text for text export.
Markdown `mathDelimiterStyle` accepts `auto` (the default), `dollar`, or
`backslash`.
See `index.d.ts` for format-specific options.
`inspect` accepts DOCX and binary DOC. It returns `coreProperties`, optional `extendedProperties`, optional language ratios, `hasTrackedChanges`, and `hasComments`. Properties unavailable in a source format are `null`; language ratios are based on tagged letters. DOC comment detection uses annotation references, separately from the SummaryInformation document description.
The optional `onProgress` callback receives the current phase, completed and
total paragraph units, and a nullable percentage. Supplying it enables the
lightweight paragraph-counting pre-pass.
PDF export returns a `Uint8Array`. Register fonts before the first PDF export; the
registered family names are used for document font selection, and unregistered
families fall back to a registered face. Register one face per family; bold and italic
are synthesized when requested. Add font files to your own static assets
or load them from another source. The bundled demo uses Noto Sans under the SIL Open
Font License; its font and license are in `demo/fonts`.

## Build locally

```powershell
./DocxportNet.Wasm/build-package.ps1
cd ./DocxportNet.Wasm/bin/Release/net10.0/publish/wwwroot
npm pack
```

## Publishing setup

The first `docxport` version must be published manually from the validated tarball with npm 2FA and `npm publish <tarball> --access public`. Then configure the package's npm trusted publisher for `gaspardpetit/Docxport.Net`, workflow `publish-npm.yml`, and the `npm publish` action. Published GitHub Releases subsequently publish through OIDC without an npm token.

HTML and Markdown options also accept `emitCachedPageBreakAnnotations: true` (default false). HTML shows a short dashed inline separator and Markdown emits an inline `<!-- page break -->` comment, without splitting tables or pages. These represent possibly stale `w:lastRenderedPageBreak` source cues, not computed page numbers. See `docs/cached-pagination-cues.md` for scope and examples.

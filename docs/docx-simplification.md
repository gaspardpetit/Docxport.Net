# DOCX simplification

`DxpDocxSimplifier` reduces ordinary run/text fragmentation in a cloned DOCX package. It does not evaluate fields, select revision views, rebuild stories, flatten styles, or remove document features except explicitly selected cleanup. The input byte array or file is left unchanged.

```csharp
var result = DxpDocxSimplifier.Simplify(docxBytes,
    new DxpDocxSimplificationOptions {
        RemoveProofErrors = true,
        RemoveNoProof = false
    });
File.WriteAllBytes("simplified.docx", result.DocumentBytes);
Console.WriteLine($"Merged {result.Report.RunsMerged} runs");

// File convenience overload; input and output must have different paths.
DxpDocxSimplifier.Simplify("input.docx", "output.docx");
```

The document-level API returns a result containing `DocumentBytes` and a report with `PartsChanged`, `ParagraphsVisited`, `RunsMerged`, `TextNodesMerged`, `ProofErrorsRemoved`, `NoProofRemoved`, `RsidAttributesRemoved`, `RsidElementsRemoved`, and `GoBackBookmarksRemoved`. Counts describe actual structural changes, not estimates of rendering equivalence. If nothing changes, the returned bytes are identical to the input (in a separate array).

## CLI

```sh
docxport input.docx --simplify
docxport input.docx --simplify -o cleaned.docx --remove-proof-errors --remove-rsid-info
```

`--simplify` uses the standalone package API and prints a summary of changes. It writes `<name>.simplified.docx` beside the input by default. Use `-o` or `--output` for a different DOCX path.

Run merging and text-node consolidation are enabled by default. Pass `--no-merge-runs` or `--no-consolidate-text` to disable them independently. To run only the removal options you select, pass both switches.

Optional removals are available through `--remove-proof-errors`, `--remove-no-proof`, `--remove-rsid-info`, and `--remove-go-back-bookmark`.

## Options and compatibility

| C# / JavaScript option | Default | Behavior |
|---|---|---|
| `MergeEquivalentRuns` / `mergeEquivalentRuns` | `true` | Join eligible adjacent sibling runs with matching explicit properties |
| `ConsolidateTextNodes` / `consolidateTextNodes` | `true` | Join adjacent ordinary text nodes only when whitespace behavior is unambiguous |
| `RemoveProofErrors` / `removeProofErrors` | `false` | Remove spelling/grammar range markers in processed paragraphs |
| `RemoveNoProof` / `removeNoProof` | `false` | Remove direct noProof in processed runs and noProof in styles; changes future proofing behavior |
| `RemoveRsidInfo` / `removeRsidInfo` | `false` | Remove editing-session RSID metadata; loses comparison/merge provenance |
| `RemoveGoBackBookmark` / `removeGoBackBookmark` | `false` | Remove complete, unambiguous `_GoBack` bookmark pairs; loses the saved editing-position target |

Passing an options object with both consolidation options disabled performs only explicitly enabled cleanup. Future filters can be added as optional properties; existing defaults and the conservative eligibility policy should remain stable. No callbacks, walker internals, or third-party types are part of this public contract.

`RemoveRsidInfo` / `removeRsidInfo` defaults to `false`. When enabled, it removes known WordprocessingML RSID attributes throughout processed Word parts (including styles, numbering and settings), and removes the settings `w:rsids` list and `w:rsid` elements, including style revision identifiers. It preserves tracked revision wrappers, IDs, authors and dates, bookmarks, style references, and unrelated attributes. This discards editing-session provenance used for comparison/merging; it does not accept or reject revisions. The report counts individual attributes and removed element subtrees separately (a settings list counts once, including its entries).

`RemoveGoBackBookmark` removes only bookmark starts named exactly `_GoBack` and their matching ends. Matching is scoped to each processed Word part and supports ranges spanning paragraphs. Other bookmarks and their contents remain intact. Missing or duplicate IDs/ends, unsupported IDs, and reversed ranges are left untouched. `GoBackBookmarksRemoved` counts pairs, not individual XML elements. Cleanup runs before paragraph consolidation, so removing these range barriers can enable further run merges. This removes a navigation target, without changing text or formatting; it does not accept revisions or remove comments.

## Conservative boundaries

The first version merges only nonempty ordinary text runs without run attributes. Different style references or explicit run properties stay distinct, even when inherited formatting makes them look alike. By default, attributes such as RSIDs are preserved and prevent run merging; enable `RemoveRsidInfo` to remove known Word RSIDs before merging. Other attributes remain merge barriers.

The supported property set is deliberately narrow: fonts and style references, bold/italic, case, strike/underline, color/highlight, font size, language, visibility, and proofing flags. Runs with shading, spacing, kerning, scaling, positioning, fit-text, RTL/complex-script directives, revision properties, nested property elements, or extensions stay untouched. This can leave documents partly or entirely fragmented.

Paragraphs and wrappers are retained. Hyperlinks, inline content controls, and custom XML runs can have their own local run sequences simplified. Revisions, fields, math, drawings, range markers, tabs, breaks, symbols, and unknown inline content form barriers. Empty/property-only runs remain intact. Text inside deletion wrappers is not flattened into ordinary text.

Text values are never trimmed. Effective inherited `xml:space` is respected. If a default-space text node has leading/trailing XML whitespace, its boundary remains intact; run shells may still merge while retaining those separate text elements. All ordinary styles, numbering, relationships, notes, comments, drawings, and opaque content remain in the package.

The package API processes recognized Word paragraph nodes in body/table content, headers/footers, notes, comments, glossary parts, and nested textboxes, independently within each part. Opaque/unrecognized XML is preserved. It does not choose or discard alternate representations. Cleanup inside unsupported/revision wrappers is deliberately limited; the options do not mean every possible marker anywhere in arbitrary XML is removed.

This is content- and explicit-formatting-preserving consolidation, not a universal pixel-identical rendering guarantee. Word can observe run boundaries during shaping/layout. The guards exclude known sensitive properties, but unusual inherited formatting and scripts still require document-specific rendering validation.

## Combine with field resolution

Existing DOCX export is unchanged unless `DocxSimplification` is supplied:

```csharp
var resolved = DxpDocxExport.Export(docxBytes, new DxpExportOptions {
    FieldEvalMode = DxpFieldEvalExportMode.Evaluate,
    DocxSimplification = new DxpDocxSimplificationOptions { RemoveProofErrors = true }
}, fieldEval: evaluator);
```

The existing walker/field pipeline reconstructs a paragraph, then the local engine simplifies it at scope completion. One idempotent final sweep covers paragraphs created by structural normalization, cloned comments, and style proofing declarations. No XML is sent through field evaluation a second time. This reuses the existing output DOM rather than recording/replaying callbacks against mutable context.

Field policy remains independent: use `FieldEvalMode.None` to bypass evaluation, or the existing DOCX preservation policy. Enabling simplification alone does not change those choices.

DOCX export reconstructs supported stories and performs its existing normalization. Its fidelity limits still apply. Use the standalone package API when only simplification is needed and story reconstruction is undesirable. Both APIs use the same local engine; the implementation is DOM-backed, not bounded-memory ZIP/XML streaming.

## JavaScript / TypeScript

The browser package exposes the same four options and report fields in camelCase:

```ts
const docxport = await createDocxport({ assetBaseUrl: "/docxport/" });
const { documentBytes, report } = await docxport.simplifyDocx(inputArrayBuffer, {
  removeProofErrors: true
});
// documentBytes is a Uint8Array; input may also be a Uint8Array.
console.log(report.runsMerged);

const resolved = await docxport.resolveDocx(documentBytes, {
  fields: { mode: "evaluate", variables: { Customer: "Ada" } },
  simplification: { removeProofErrors: true }
});
```

`simplifyDocx` accepts DOCX, not binary DOC. It performs no field evaluation. `resolveDocx` retains its existing DOC/DOCX behavior. The internal WASM bridge serializes document bytes as base64 alongside its report; the public JavaScript wrapper returns a `Uint8Array` and hides that transport detail. This temporarily adds memory overhead for large files.

## Verification and provenance

The original regression fixtures cover style inheritance distinctions, whitespace, attributes, structural/revision barriers, optional cleanup, package-part preservation, notes/textboxes, idempotence, source preservation, large fragmented paragraphs, field output/normalization, and browser/C# contracts.

A manual Word-rendered sanity check compared six original minimal before/after document pairs: bold text, mixed styles, default-edge whitespace, preserved whitespace, proofing cleanup, and split word fragments. Their Word-exported PDFs rendered identically at 144 DPI using PyMuPDF, and the comparison images were inspected. This is evidence for those cases, not a full rendering-corpus guarantee.

The browser smoke test exercises the published, trimmed runtime and the public JavaScript wrapper:

```powershell
dotnet publish DocxportNet.Wasm/DocxportNet.Wasm.csproj -c Release -o artifacts/simplification-wasm -p:WasmBuildNative=false
# From DocxportNet.Wasm/smoke, after npm ci and installing Playwright Chromium:
node simplification-browser-smoke.mjs ../../artifacts/simplification-wasm/wwwroot
```

The algorithm is independently implemented under this repository's MIT license. [Clippit](https://github.com/sergey-tihon/Clippit) and [Anthropic's merge_runs.py](https://github.com/anthropics/skills/blob/main/skills/docx/scripts/merge_runs.py) informed the investigation. No upstream transformation code or tests were copied or translated. See the [design and behavioral probes](design/docx-simplification.md) for the reuse assessment and pinned sources.

# Conservative DOCX simplification

Status: initial implementation is available. See [public API and current preservation limits](../docx-simplification.md). The investigation below records the rationale; its implementation sequence describes the original plan.

Worktree: `D:/git/Docxport.Net-simplifier`, branch `feat/docx-simplification`, based on `main` at `cdc5bb0a` (includes grouped-textbox traversal, PR #324). Keep this work independent of the PDF/Pdfxport integration branch.

## Goal and preservation contract

Reduce unnecessary WordprocessingML fragmentation before LLM editing while retaining text, explicit formatting, style references, document structure, and editing semantics. Continue using the existing walker and DOCX export path, including field evaluation when explicitly requested.

Run merging is intended to preserve presentation, but is not an unconditional pixel-identical operation for arbitrary WordprocessingML. Whitespace policy, shaping/kerning, fit-text ranges, and unusual run properties need characterization. The existing Word run-boundary/kerning/spacing fixtures are useful visual checks. Do not describe the feature as universally presentation-neutral before that work is done.

Separate the local simplifier's contract from the existing exporter's contract: `DxpDocxVisitor` clones the package, rebuilds supported stories, and performs final normalization. Unsupported content or normalization may already differ from the original input. Compare optimized output with an unsimplified export to isolate simplifier changes, and also compare with original input before claiming original-document preservation.

## First scope

The feature itself is opt-in. The public options are documented in the usage guide; the following table describes the intended operations.

| Operation | Default inside an enabled simplifier | Boundary |
|---|---|---|
| Merge equivalent text runs | On | Adjacent sibling text-only runs; same explicit properties and supported attributes |
| Consolidate adjacent `w:t` elements | On | Only when text values and effective whitespace behavior can both be preserved |
| Remove `w:proofErr` | Off | Explicit optional spelling/grammar range-marker cleanup |
| Remove `w:noProof` | Off | Separate option; changes future proofing behavior |

`proofErr` cleanup changes proofing annotations, including their possible on-screen display, without removing document text or printed formatting. `noProof` controls whether text is checked; it is not an error marker. Keep these independent.

For `noProof`, distinguish direct run properties from inherited style properties. A paragraph-local pass can remove direct `noProof`; it cannot remove inherited declarations in `styles.xml`. Do not advertise document-wide removal unless a separately scoped style-part pass is implemented and tested. That pass must not flatten or remove styles.

Explicit bold and inherited bold remain distinct, even if they look identical now. Do not resolve effective styles to make additional runs eligible for merging.

RSID removal was deferred from the initial scope and is now available as the opt-in `RemoveRsidInfo` option; see the public API guide. The opt-in `RemoveGoBackBookmark` option now also removes complete, unambiguous `_GoBack` ranges while preserving ordinary bookmarks. Continue to defer cached page-break cleanup, smart-tag unwrapping, revision acceptance, comment removal, field flattening, bookmark removal, content-control removal, style flattening, and package minimization. Keep all existing exports unchanged unless simplification is explicitly selected. Field evaluation must remain a separate policy choice.

## Upstream investigation

Sources inspected:

- [Clippit MarkupSimplifier](https://github.com/sergey-tihon/Clippit/blob/6722b6a54ad7a26f9130017c6a93572eea10dc00/Clippit/Word/MarkupSimplifier.cs).
- [Clippit run coalescing](https://github.com/sergey-tihon/Clippit/blob/6722b6a54ad7a26f9130017c6a93572eea10dc00/Clippit/PtOpenXmlUtil.cs), `WordprocessingMLUtil.CoalesceAdjacentRunsWithIdenticalFormatting`.
- [Anthropic merge_runs.py](https://github.com/anthropics/skills/blob/e4bb5d960d87126ff3b3a8af1a104b7db67560ba/skills/docx/scripts/merge_runs.py) and its [whitespace helper](https://github.com/anthropics/skills/blob/e4bb5d960d87126ff3b3a8af1a104b7db67560ba/skills/docx/scripts/office/helpers/__init__.py).

An isolated .NET 10 console probe ran Clippit NuGet **3.10.5**, calling `Clippit.Word.MarkupSimplifier.MergeAdjacentSuperfluousRuns(XElement)` on standalone paragraphs. The package contains net10.0/net11.0 assemblies, while Docxport.Net targets net8.0/netstandard2.0. It also brings rendering dependencies unrelated to this narrow operation. No Clippit dependency was added to the library or solution. Older package versions were not evaluated.

A separate Python probe loaded only the pinned script's local merge helpers and whitespace helper through the AST. It did not execute the CLI, ZIP processing, or automatic proofing/RSID removal. These are behavioral experiments, not rendering tests.

The six original probe inputs and outputs are recorded in [docx-simplification-probes.json](docx-simplification-probes.json). The scratch programs and downloaded reference sources remain under ignored `artifacts/simplification-spike/` in this worktree.

| Case | Clippit 3.10.5 paragraph operation | Anthropic local helpers |
|---|---|---|
| Identical direct bold properties | Merges to one run/text element | Merges to one run/text element |
| Inherited versus explicit bold | Keeps separate | Keeps separate |
| Different run RSID attributes | Merges and drops both attributes | Merges and retains only the first run's attribute; the full script removes RSIDs automatically |
| Default-space `A ` followed by ` B` | Produces one text element containing `A  B` | Produces `AB` using its edge-trimming policy |
| Multiple `w:t` children in one run | Leaves that run and its neighbor separate in this probe | Consolidates all three text elements |
| Two deletions with different revision IDs, same author/date | Combines wrappers, retaining the first ID | Keeps the two revision wrappers separate |

Whitespace results are XML-level observations; Word rendering was not tested here. They show why simply concatenating raw values or importing a trimming rule is insufficient for the preservation contract.

### Reuse decision

Clippit can technically operate on a buffered paragraph; it does not require a complete package for this narrow method. Direct production reuse is nevertheless not the preferred first implementation:

1. Its current target frameworks are incompatible with the library's targets.
2. The operation rebuilds eligible runs without preserving their attributes and can coalesce revision wrappers.
3. The complete `SimplifyMarkup` pipeline performs more transformations than the proposed first scope, even with removal flags disabled.
4. Conversion between SDK nodes and LINQ-to-XML, plus safe re-emission, would still need an adapter.

Anthropic's algorithm is a simpler conceptual reference for adjacency and text-node consolidation. Its full script is not an optional-cleanup adapter: it always removes proofing markers and run RSIDs, handles only `word/document.xml`, uses serialized explicit `rPr` comparisons, and does not comprehensively validate run/text attributes. Its whitespace helper checks direct `xml:space`; our eligibility checks must account for inherited `xml:space` too. Use expanded namespace names/SDK types rather than local-name-only matching.

Recommendation: implement a small independent C# consolidation engine against the behavioral specification below. Use upstream code for comparison and case discovery; do not translate either implementation line-for-line and describe it as independent.

## Buffering and integration design

The existing pipeline is event-driven but DOM-backed, not bounded-memory XML streaming.

Preferred first experiment:

```text
walker -> context / field middleware -> DxpDocxVisitor
                                       -> reconstructed paragraph completes
                                       -> local consolidation / optional proofing pass
                                       -> continue existing DOCX completion
```

`DxpDocxVisitor.VisitParagraphBegin` already creates a paragraph shell and appends visitor output to it. Its completed paragraph is the required buffered segment. Apply the independent engine at that paragraph scope's completion, once its child scopes have closed. It may remain attached to the output DOM; attaching/detaching is an implementation detail to validate. No XML re-walk or second field evaluation is needed.

This refines the earlier middleware proposal: buffering all paragraph callbacks is possible, but forwarding arbitrary visitor events and replaying them later against the same mutable `DxpIDocumentContext` is unsafe without explicit context snapshots. Run, field, table, part, and nested-paragraph state can have changed by replay time. Buffer the reconstructed XML first, while keeping existing visitor decisions synchronous.

Keep the engine independent of the walker and effective-style resolver so it can later be used by a safe node-transform adapter or a reader/writer implementation. Do not reuse the existing `DxpSimplifyParagraphRunsTransformer` or its rebuilding helper: those intentionally flatten inline content and discard formatting/structure.

Before choosing public API, prove paragraph-completion integration with ordinary paragraphs, grouped/nested textboxes, evaluated fields spanning paragraphs, and structured results. Existing final normalization can create/split paragraphs after a paragraph callback completes. Ensure generated paragraphs are covered exactly once, or document limited coverage; do not silently add a full repeated package rewrite to compensate.

Do not delay return values from callbacks that select compatibility branches or determine traversal. Do not send transformed XML through the walker again, which could re-evaluate fields or duplicate drawing/textbox content.

Initial coverage: visited body/table-cell paragraphs, headers/footers, footnotes/endnotes, and nested textbox paragraphs. Verify each through the existing walker. Comments are cloned through dedicated DOCX visitor handling and need a separate explicit integration decision; leave them intact until tested. Unknown/opaque subtrees remain opaque.

## Conservative merge rules

- Only merge direct sibling `w:r` elements under the same supported container. Never cross paragraphs or wrapper boundaries.
- Preserve explicit `rPr` structure and style references. Start with strict comparison; accepting fewer equivalent representations is preferable to removing formatting distinctions.
- Preserve supported run attributes and require compatibility. Initially skip runs with unknown/stateful attributes; never discard attributes merely because two `rPr` elements match. Distinct RSIDs remain a barrier while RSID removal is disabled.
- Accept only ordinary text payloads initially. Fields/instructions, revisions, drawings, math, symbols, tabs, breaks, bookmarks, comment/range markers, and unknown elements are barriers. A known wrapper such as a hyperlink can contain its own independently processed sibling runs without being removed.
- Do not merge separate insertion/deletion/move wrappers. Defer text consolidation inside revisions until separately tested.
- Keep empty or property-only runs; their formatting can affect layout. Skip property-change tracking, fit-text ranges, and unsupported run properties rather than flattening them.
- Preserve original text elements when merely merging run shells. Consolidate text elements only when it is safe to remove their boundaries.
- If a default-space text node has leading/trailing XML whitespace, initially leave its boundary intact instead of guessing Word's treatment or stripping original text. Handle inherited `xml:space`. Preserve unknown text attributes or skip the merge.
- Preserve tabs, actual breaks, soft/nonbreaking hyphens, language, RTL/complex-script properties, and spacing/font settings. Characterize shaping, kerning, and boundary-sensitive properties with rendering tests before broadening eligibility.
- Proofing-marker removal may make runs adjacent; run-property cleanup may make properties comparable. Perform explicitly requested cleanup before consolidation. Removing one marker must not authorize crossing another structural boundary.

## Implementation sequence and acceptance gates

1. **Paragraph-completion adapter spike.** Add a no-op/local callback experiment with normal DOCX and field-result output. Confirm nesting, scope disposal, context safety, and final-normalization behavior before fixing the public options shape.
2. **Independent consolidation engine.** Original minimal fixtures cover run attributes, explicit versus inherited formatting, multiple text nodes, XML-space inheritance, ambiguous whitespace, barriers, and preserved wrapper structure. Fail closed for unsupported cases.
3. **Optional proofing cleanup.** Independent `proofErr` and direct `noProof` options. Decide style-part coverage explicitly. Verify cleanup-disabled output and the preserved document parts.
4. **Opt-in export integration.** Keep defaults and existing sample transformers unchanged. Start with DOCX output; do not alter PDF, HTML, or Markdown flows. Keep field-evaluation policy separate from simplification.
5. **Preservation and rendering review.** Check raw text/whitespace/control tokens; styles, numbering, relationships, fields, bookmarks, comments, revisions, content controls, drawings and math; SDK validation without new errors; idempotence; no source mutation; no extra changes to unrelated package parts. Compare original, unsimplified export, and simplified export separately. Use existing Word fixtures for boundary-sensitive presentation cases, not only Docxport's own renderer.

Tests must include plain and styled text, headers/footers/notes, tables, nested/grouped textboxes, preserved and evaluated fields, structured results, and unsupported inline elements. No-op simplification must preserve baseline export behavior. Do not claim reduced whole-process memory: the current output document remains a DOM.

Later, if strict package-preserving cleanup is needed independently of rebuilding/field evaluation, reuse the same local engine through a targeted package adapter. Keep that requirement distinct from the existing exporter's reconstruction behavior.

## Provenance

Docxport.Net is MIT-licensed. Clippit is MIT-licensed; Anthropic's DOCX skill is Apache-2.0-licensed. This investigation commits original probe fixtures/results and design notes, not upstream implementation code.

A future copied/adapted Clippit implementation, test, or fixture must retain applicable upstream notices and identify its source commit. A translated Anthropic implementation is adapted code and requires the applicable Apache notices/license and modification records; changing languages alone is not an independent rewrite. Track provenance per adapted file. Original implementation and independently written cases can remain under this repository's MIT license. README acknowledgement is separate from license compliance.

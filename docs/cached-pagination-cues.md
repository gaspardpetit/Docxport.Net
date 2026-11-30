# Cached pagination cues

HTML and Markdown can optionally show where a source DOCX contains `w:lastRenderedPageBreak`. This records a boundary from the last saved pagination. It may be incomplete or stale; it does not identify a reliable page number or request a new page.

```csharp
var config = DxpHtmlVisitorConfig.CreateRichConfig();
config.EmitCachedPageBreakAnnotations = true;
var html = DxpExport.ExportToString(bytes, new DxpHtmlVisitor(config),
    new DxpExportOptions { FieldEvalMode = DxpFieldEvalExportMode.None });
```

The same `EmitCachedPageBreakAnnotations` option is available on `DxpMarkdownVisitorConfig`. It defaults to `false` in all presets. It is independent of `EmitPageNumbers` (which controls page-number content).

Browser JavaScript:

```javascript
const html = await docxport.export(bytes, {
  format: "html",
  fields: { mode: "none" },
  html: { emitCachedPageBreakAnnotations: true }
});
```

For Markdown, use `format: "markdown"` and `markdown: { emitCachedPageBreakAnnotations: true }`.

HTML emits a short dashed horizontal separator as an inline `span.dxp-cached-page-break`, with `data-pagination-source="last-rendered"`, an accessible label and a tooltip identifying the cue as possibly stale. Markdown emits the inline comment `<!-- page break -->`, visible in the raw source rather than as a rendered label. The HTML separator occupies space; this option is not a promise of unchanged visual layout.

The markers stay inside their surrounding runs, hyperlinks, table cells and nested textboxes. They do not split paragraphs, tables, or pages. In particular, Markdown does not insert a block horizontal rule that could corrupt table/list structure. Cues follow the existing tracked-change visibility and suppression policies. Markdown code paragraphs omit cues so the comment does not become literal code content.

Only markers reached by the existing export traversal are annotated. Unsupported/opaque content remains subject to the exporter's existing limits, and replacing a field result through evaluation can remove its source cues. No boundaries are inferred when markers are absent, and no counter combines markers from different stories into page numbers. Explicit page/section breaks retain their existing handling.

This feature does not reconstruct saved pages or select/repeat headers and footers per page. HTML continues to use its existing section-level header/footer selection.

# Document-default marker color after Normal's ancestry

When an ordinary paragraph outside a list-style cycle reaches its first-defined
entry without a color, the existing Normal fallback now uses document-default
run color after Normal and its known acyclic ancestors have no declaration.
Normal must have a stable ID and the reserved name. Existing selection, identity
conflict, cycle and definition-order boundaries are retained. A dangling final
reference ends the known chain, matching Word in the captured cases.

29 fresh synthetic DOCX/Word PDF pairs and four reused source/PDF pairs cover
ancestor depths one/two/three, list cycles of one/two/three styles, RGB/auto,
absent defaults, unbased Normal, missing tails, flags/aliases, ancestor order,
theme base and tint/shade endpoints. Controls preserve own/ancestor color and
auto, direct level/paragraph-mark colors, missing IDs, cyclic Normal ancestry
and reverse list-style order. All 33 sources validate for Office2013 after
compatibility processing. Four font/color configurations and source XML
immutability are tested.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, visible labels, glyph/strike RGB and independent red underline
RGB are recorded in word-evidence.json. The rendered contact sheet was inspected.
31 cases match Word; two import-repair guards retain existing marker paint.

Four previously guarded cases are promoted with their retained Word captures;
their old export/browser evidence remains historical. CLI comparisons allow
only the exact outer marker foreground declaration to change, preserving other
marker declarations and the rest of the HTML. Plain HTML, Markdown and text
must remain identical. Browser component PDFs compare marker glyph/strike RGB
and independent underlines on gray; whole-page layout is outside that check.
Only generic synthetic documents are submitted.

Final CLI checks: 396 target pairs, 92 rich marker-color-only changes and
304 unchanged; marker HTML identical across four rich revision modes. All
1,376 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 31 supported cases, including 21 visible fixes;
two import-repair guards retain prior paint.

Cyclic-Normal expectations promoted by HtmlMarkerNormalCyclicDefaultColor.
Retained Word captures remain authoritative; earlier export/browser evidence
for those cases is historical.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

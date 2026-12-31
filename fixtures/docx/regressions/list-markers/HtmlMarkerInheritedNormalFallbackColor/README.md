# Inherited color for a named Normal marker fallback

When selected Normal has no own color, Word can inherit one from its acyclic
paragraph-style ancestry. The previous HTML marker fallback read only Normal's
own run/mark properties and lost the ancestor's purple. Preserve own declarations
first, require a stable Normal style ID, then validate the entire known Normal chain for cycles before reading
ancestor declarations from nearest to farthest. Use ordinal IDs and the existing
typed paragraph-style lookup. A dangling reference ends the known chain; a local
color on an existing ancestor before it is retained in the Word capture.

Keep the entry-first list-cycle boundary, Normal selection and identity-conflict
policy unchanged. Only named Normal gains inherited lookup. A Word-matching
ID-only black-paint control protects against importing an ordinary custom style's
purple. Own and ancestor auto declarations still mask farther colors. Cyclic
ancestry, missing-base-only/no-color paths, alternate list-cycle order, intermediate
modifiers, selected-in-cycle and the unresolved ID-conflict case retain earlier
paint. No shared body/DOC/PDF helper or original local PDF/layout edits change.

40 fresh generic DOCX/Word PDF pairs plus seven reused sources form 47 cases.
39 cases match Word; eight guards preserve earlier paint without claiming Word
correctness. Reuse/promote three acyclic Normal-inheritance guards with retained
Word PDFs; earlier export/browser evidence stays historical. Other controls
retain own Normal color, a selected-in-cycle guard, the unresolved ID-conflict
paint and an already correct purple match.

Fresh cases cover ancestor depths one/two/three, list cycles of one/two/three
styles, RGB/auto, nearest run/mark and run-before-mark priority, compatibility
choice/fallback, theme base/endpoints, Normal flags/aliases, ancestor definition
order, ordinal IDs, color before a missing tail, own color priority, direct level/
mark overrides and nearer prefix/entry colors. Cycle guards include a nearer
color before a farther cycle, requiring full-chain validation before lookup.
Word opened read-only, exported PDFs and closed without saving repairs. Source/
PDF hashes, visible labels, glyph/strike RGB and independent red underline RGB
are recorded; rendered contact sheet inspected.

45 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. The initial 46-case baseline had 27 failures and 19 passing controls.
A final missing-ID probe reproduced a new purple-paint regression before the
stable-ID guard; its existing black paint is now preserved.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only the exact outer marker foreground color declaration may change. Marker HTML
must be identical across rich revision modes for these untracked sources. Browser
component PDFs compare glyph/strike RGB and independent red underlines against
Word on gray, making white visible. Body/whole-page layout is outside this
comparison. All submitted inputs are generic synthetic fixtures.

A missing Normal ID can require Word import repair that raw-ID cycle validation
cannot model. The byte-identical missing-ID Word probe uses black; the new guard
retains that existing paint instead of importing purple. Own declarations keep
their earlier priority. Final export checks passed: 564 target pairs (108 rich
color-only changes, 456 unchanged), 1,333 prior rich HTML controls unchanged,
and the local-only sequence/hash unchanged. Browser component checks match Word
for all 39 supported cases, including 25 visible fixes; eight guards retain
prior paint.

Document-default tail expectations promoted by HtmlMarkerNormalDocDefaultTailColor.
Retained Word captures remain authoritative; earlier export/browser evidence
for those promoted cases is historical.

Cyclic-Normal expectations promoted by HtmlMarkerNormalCyclicDefaultColor.
Retained Word captures remain authoritative; earlier export/browser evidence
for those cases is historical.

Inherited named-Normal identity-conflict expectations promoted by
HtmlMarkerNormalConflictInheritedColor using retained Word captures. Earlier
export/browser evidence for the promoted source is historical.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Reused cycle-source expectations now match retained Word captures through
HtmlMarkerOrdinaryCycleImportColor. Source/PDF bytes and locations are unchanged;
earlier CLI/browser evidence and guard totals for those reused cases are historical.

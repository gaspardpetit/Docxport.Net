# Inherited color for a named Normal marker fallback

When selected Normal has no own color, Word can inherit one from its acyclic
paragraph-style ancestry. The previous HTML marker fallback read only Normal's
own run/mark properties and lost the ancestor's purple. Preserve own declarations
first, then validate the entire known Normal chain for cycles before reading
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

39 fresh generic DOCX/Word PDF pairs plus seven reused sources form 46 cases.
38 cases match Word; eight guards preserve earlier paint without claiming Word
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

44 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 27 failures and 19 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only the exact outer marker foreground color declaration may change. Marker HTML
must be identical across rich revision modes for these untracked sources. Browser
component PDFs compare glyph/strike RGB and independent red underlines against
Word on gray, making white visible. Body/whole-page layout is outside this
comparison. All submitted inputs are generic synthetic fixtures.

Target comparisons: 552 CLI pairs, 108 rich marker-color-only changes and 444
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 38 supported
cases, fixing 25 visible mismatches; eight guards and existing correct paint
remain intact. Exact foreground-property removal preserves every other marker
declaration across all target pairs.

All 1,333 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. A strict cached comparison of all 552 target
pairs removes only the exact outer marker color declaration and preserves
every other marker declaration. No private input or content is submitted.

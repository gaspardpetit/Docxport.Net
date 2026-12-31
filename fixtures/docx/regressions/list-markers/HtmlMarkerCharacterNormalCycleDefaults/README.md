# Character Normal-ID document defaults after a colorless cycle

After an ordinary non-entry-first style cycle's readable prefix has no color, and no style is named Normal, Word creates an implicit paragraph Normal from document defaults. A character style whose ID is Normal does not supply paragraph fallback color. Permit this identity in the existing absent-Normal path. Only HTML list-marker color resolution changes; no source styles, IDs or links are rewritten.

27 fresh generic DOCX/Word PDF pairs cover two/three-member cycles, inherited and style-mark colors, compatibility choices, ordinary custom defaults, absent/off flags, lowercase/uppercase reserved IDs, absent names, aliases, definition order, document-default RGB/auto/absence and theme tint/shade. Every fixture has exactly one reserved Normal ID, on a character style, and no style named Normal. 25 sources validate directly for Office 2013; two retain the existing narrow style-pPr/rPr schema exception accepted by Word.

Eleven in-memory guards cover unknown paragraph-default flags, character Normal names, duplicate/case-colliding reserved IDs, table and numbering reserved-ID types. Padded names remain on their prior identity-repair path. Declarations before the stopping point, entry-first cycles, selected-in-cycle handling and named-Normal fallback retain their existing priorities. Tests assert exact cycle definition order, colorless cycle members, four font/color configurations and source XML immutability.

Word opened fresh sources read-only, exported PDFs and closed without saving repairs. Source/PDF hashes, labels, glyph/strike RGB and independent red underlines were verified. Word and before/after browser samples were inspected. One earlier guarded case now matches its retained Word capture without changing its source/PDF bytes or location; its earlier export/browser evidence is historical.

All 28 supported Word/browser cases match Word, correcting 25 visible paint mismatches. Browser components compare marker paint in Arial 12pt on gray, not whole-page geometry. Four representative before/after HTML files are retained. CLI comparisons allow only exact outer marker foreground changes in rich HTML; four plain revision modes, Markdown/plain Markdown and text remain unchanged. Body/DOC/PDF rendering and local PDF/layout work are untouched. Only generic synthetic fixtures are submitted; this is not a general identity-repair or OOXML-compliance claim.

Final checks: 336 target CLI pairs, 104 foreground-only changes, 232 unchanged.
All 2,063 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,421 passed, one existing skip
(10 m 5 s). Focused marker suite: 2,687 passed. .NET Standard 2.0: 46 existing
warnings, zero errors. Baseline/full suite: main 2ea405c6; rebased onto main 371197b8.

All 2,716 marker and table-header tests pass after rebase.

The two table/numbering identity tests now expect document-default marker color,
matching fresh Word fixtures in HtmlMarkerNonParagraphNormalCycleDefaults.
Their earlier guard classification is historical; the other nine guards remain.
Source/PDF evidence in this group is unchanged.

# Document defaults after a colorless cycle without named Normal

When an ordinary non-entry-first style cycle has a colorless readable prefix and no style named Normal, Word uses an implicit Normal from document defaults. An unrelated default style's own color, including one whose ID is Normal, does not supply this fallback. This fix applies only to HTML list-marker color resolution and never rewrites source styles, IDs or links.

65 fresh generic DOCX/Word PDF pairs cover absent names, aliases, default flags, reserved-ID spelling, document-default RGB/auto/theme modifiers, ancestry and style-mark priority. 63 sources validate for Office 2013; two retain the existing narrow style-pPr/rPr schema exception accepted by Word. Nine in-memory tests guard unknown default flags, character Normal names and reserved-ID collisions. Tests assert cycle definition order, colorless members, four font/color configurations and source XML immutability.

Padded Normal names and reserved character IDs retain their previous identity-repair path. Word uses the padded name's own green and document-default brown for the character-ID case; these remain known mismatches outside this change. Duplicate reserved IDs, unknown flags, declarations before the stopping point, entry-first and selected-in-cycle paths retain prior handling.

Word opened sources read-only, exported PDFs and closed without saving repairs. Source/PDF hashes, labels, glyph/strike RGB and independent red underlines were verified. Word/before/after samples were inspected. One earlier guard is promoted without changing its source/PDF bytes or location. Its earlier export/browser evidence is historical.

Across 66 Word/browser cases, 64 supported cases match Word and 57 visible paint mismatches are corrected; two identity guards remain unchanged. Browser components compare marker paint at Arial 12pt on gray, not whole-page geometry. Four representative before/after HTML files are retained. Only generic synthetic fixtures are submitted; body/DOC/PDF and local PDF/layout work are outside this change.

Final checks: 792 target CLI pairs, 240 exact foreground changes and 552 unchanged.
All 1,998 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,365 passed, one existing skip
(6 m 41 s). .NET Standard 2.0: 46 existing warnings and no errors.

The full-suite and CLI comparisons use baseline c2fa7b9b. Rebased onto main
4004ea37 (independent table vertical-alignment fix) before submission; all 2,667
marker and table-alignment tests pass after rebase.

Character Normal-ID cases promoted in HtmlMarkerCharacterNormalCycleDefaults
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Padded Normal cases promoted in HtmlMarkerPaddedNormalCycleFallback
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

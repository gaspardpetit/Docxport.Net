# Space-padded Normal fallback after a colorless cycle

Word recognizes an unambiguous paragraph style named with ASCII spaces around Normal. After an ordinary non-entry-first style cycle's readable prefix has no color, use that Normal's own/inherited/document-default fallback instead of retaining an implicit black marker. Reuse the existing marker-only Normal ancestry reader, including cyclic-ancestry discard. No source names, IDs, links or styles are rewritten.

Require exactly one case-insensitive trimmed Normal name, paragraph/untyped identity, a nonempty unpadded unique ID and no other reserved Normal ID. Recognize only ASCII-space padding. Duplicate names/IDs, character/table/numbering names, missing/padded IDs, other whitespace and unknown paragraph-default flags retain their previous guarded path. Exact named-Normal handling, declarations before the stopping point, entry-first and selected-in-cycle paths keep their priorities.

38 fresh generic DOCX/Word PDF pairs cover own RGB/auto, inherited colors and depth, style-mark precedence, compatibility choices, case-sensitive ancestry IDs, themes, cyclic Normal/document defaults, off/absent default flags, other ordinary defaults, left/right/multiple/case-varied padding, untyped identity and custom ID. 36 validate directly for Office 2013; two retain the existing narrow style-pPr/rPr schema exception accepted by Word. Eighteen in-memory guards test adjacent unsupported identities. Tests assert cycle colorlessness and definition order, exact padded identity shape, four font/color configurations and source XML immutability.

Word opened sources read-only, exported PDFs and closed without saving repairs. Source/PDF hashes, labels, glyph/strike RGB and independent red underlines were verified. Word and Word/before/after browser samples were inspected. One earlier guarded case is promoted without changing its source/PDF bytes or location; earlier guard totals and export/browser evidence for that case are historical.

All 39 supported Word/browser cases match Word, correcting 34 visible paint mismatches. Browser components compare Arial 12pt marker paint on gray, not whole-page geometry. Four representative before/after HTML files are retained. CLI comparisons permit only exact outer marker foreground changes in rich HTML. Four plain revision modes, Markdown/plain Markdown and text remain unchanged. Body/DOC/PDF rendering and the original local PDF/layout worktree are untouched. All submitted inputs are generic synthetic fixtures; broader import repair and universal OOXML correctness are not claimed.

Final checks: 468 target CLI pairs, 144 foreground-only changes, 324 unchanged.
All 2,090 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,524 passed, one existing skip
(6 m 16 s). Focused marker suite: 2,743 passed. .NET Standard 2.0: 46 existing
warnings, zero errors. Baseline and submission base: main 6caae756.

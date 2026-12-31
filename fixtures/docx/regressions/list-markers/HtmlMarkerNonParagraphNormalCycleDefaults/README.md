# Table and numbering Normal-ID document defaults after a colorless cycle

When an ordinary non-entry-first style cycle has a colorless readable prefix and no style is named Normal, Word creates an implicit paragraph Normal from document defaults. A table or numbering style with the reserved Normal ID does not provide paragraph fallback declarations. Admit these two remaining valid style types in the existing absent-Normal fallback, alongside character styles. Only HTML list-marker color resolution changes; no source styles, IDs or links are rewritten.

40 fresh generic DOCX/Word PDF pairs cover both types across two/three-member cycles, inherited/style-mark colors, compatibility choices, off/absent and other ordinary defaults, case-varied reserved IDs, absent names, aliases, document-default RGB/auto and theme tint/shade. Every fixture has exactly one reserved Normal ID on the stated table/numbering type and no style named Normal. 36 sources validate directly for Office 2013; four retain the existing narrow style-pPr/rPr schema exception accepted by Word.

Nine in-memory guards retain unknown paragraph-default flags, character Normal names and duplicate/case-colliding reserved IDs. Three additional characterization cases confirm the existing FormatException for invalid style-type lexical values during numbering normalization, before marker-color resolution; baseline/current CLI probes confirm the same failure. Two earlier in-memory table/numbering guards now expect document-default color, matching these Word captures. Padded names, named-Normal conflicts, declarations before the stopping point, entry-first and selected-in-cycle paths retain their existing handling. Tests assert cycle definition order and colorlessness, the exact reserved type, four font/color configurations and source XML immutability.

Eight preliminary external Word probes established the shared table/numbering rule before production changes. Fresh fixture captures opened Word sources read-only, exported PDFs and closed without saving repairs. Source/PDF hashes, labels, glyph/strike RGB and independent red underlines were verified. Word and Word/before/after browser samples were inspected. No earlier source/PDF fixture requires promotion or changes.

All 40 supported Word/browser cases match Word, correcting 36 visible paint mismatches. Browser components compare Arial 12pt marker paint on gray, not whole-page geometry. Four before/after HTML samples are retained. CLI comparisons permit only exact outer marker foreground changes in rich HTML; four plain revision modes, Markdown/plain Markdown and text remain unchanged. Body/DOC/PDF rendering and local PDF/layout work are untouched. All submitted fixtures are generic synthetic inputs. Broader import repair and universal Word/OOXML parity are outside this change.

Final checks: 480 target CLI pairs, 152 foreground-only changes, 328 unchanged.
All 2,129 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,576 passed, one existing skip
(6 m 7 s). Focused marker suite: 2,795 passed. .NET Standard 2.0: 46 existing
warnings, zero errors. Baseline/full suite: main bc6ba79e; rebased onto main 2157cf51.

Post-rebase marker/PDF-reference checks: 2,859 passed. All 40 accepted fixture
CLI exports and the local-only plain-Markdown hash are unchanged with the submission
core. The 2,169 compared marker inputs contain no field instructions.

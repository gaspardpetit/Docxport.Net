# Own RGB on Normal with surrounding ID spaces

Word retains a named paragraph Normal's own RGB declaration when its otherwise
unique ID has ASCII spaces at either edge. HTML already handled the entry-first
case but emitted black after reordered/selected ordinary cycle repair. Retain
that own color without normalizing IDs or changing ancestry traversal.

Nine generic DOCX/Word 16.0 PDF pairs cover left/right/two-sided spaces, selected
and entry-first cycles, internal spaces, black/automatic paint and direct numbering
priority. All nine sources pass Office 2013 schema validation. Four configurations
check color emission and XML immutability. Black/automatic output stays byte for
byte unchanged.

The extension requires an own RGB in style run properties and one identity after
trimming for collision detection. It does not extend inherited-only colors or
theme declarations. Missing IDs, tab/nonbreaking-space padding, trimmed, case-insensitive
ID collisions, duplicate names and unknown default flags retain their prior paths.
Twelve in-memory guards preserve these boundaries. Special cycles and unrelated
reserved-ID import paths are unchanged. Source graphs are never rewritten.

`word-evidence.json` binds source/PDF and CLI hashes. Glyph, strike and independent
red underline RGB are compared in isolated markers and complete exported HTML;
this does not establish fonts, geometry or whole-page layout fidelity. The retained
source/PDF pair stays in its original group with unchanged bytes. Superseded paint
and guard totals are historical and must not be added to current counts.

Final checks: all ten fresh/retained isolated and complete-HTML marker paints match
Word, correcting five visible mismatches. 120 target CLI pairs contain 20 changes
limited to outer marker foreground; 100 outputs are unchanged. All 2,306 earlier
accepted HTML controls and the local-only plain-Markdown sequence/hash are unchanged.
2,991 focused marker tests and 16,165 non-local tests pass, with one existing
skip (5 m 24 s). .NET Standard 2.0 builds with 46 existing warnings and zero
errors. Baseline and submission base: main 13fbef38.

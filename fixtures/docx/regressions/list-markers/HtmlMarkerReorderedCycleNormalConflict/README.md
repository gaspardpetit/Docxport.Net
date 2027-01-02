# Named Normal conflict color after an ordinary cycle repair

Word can use named Normal's color after an ordinary list-style cycle is repaired,
including reordered definitions and a selected style inside that cycle. A distinct
flagged default with reserved ID Normal does not displace the unambiguous named
paragraph Normal. Previously the non-entry-first/selected fallback guard emitted
implicit black for these conflicts even when Word used a readable Normal color.

Thirteen generic DOCX/Word 16.0 PDF pairs cover entry-first/reordered/selected cycles,
Normal's own/inherited color, discarded cyclic ancestry, white document defaults,
automatic and black paint, and direct numbering declarations. All thirteen sources pass Office 2013 schema validation. Retained source/PDF
bytes are unchanged.

Only an ordinary cycle, a unique usable named Normal ID/name and one exact flagged
paragraph reserved-ID default can use this path. Already-correct black/automatic
output is preserved byte for byte. Padded IDs, duplicate names, unknown flags,
special cycle members and unsupported theme declarations retain their prior paths.
Three new captured guards retain measured Word/HTML paint differences; they are
boundaries, not passing Word comparisons. Seven in-memory identity/theme guards
also retain previous paint. Source graphs are never rewritten.

`word-evidence.json` binds source, Word capture and CLI hashes. Glyph, strike and
independent red underline RGB are compared in isolated and complete HTML. This
evidence does not establish fonts, geometry or whole-page layout fidelity.
Historical evidence superseded for promoted sources is not an independent current
verification and must not be added to newer totals.

Final checks: 11 supported fresh/retained isolated and complete-HTML marker paints
match Word, correcting seven visible mismatches. Three new guard differences
retain prior HTML output. 168 target CLI pairs contain 28 changes limited to outer
marker foreground; 140 outputs are unchanged. All 2,293 earlier accepted HTML
controls and the local-only plain-Markdown sequence/hash are unchanged. 2,970
focused tests and 16,144 non-local tests pass, with one existing skip
(5 m 31 s). .NET Standard 2.0 builds with 46 existing warnings and zero errors.
Baseline and submission base: main 3ae3695f. Four font/color configurations and
XML immutability are checked.

Own RGB on the ASCII-space-padded named Normal ID promoted in
HtmlMarkerPaddedNamedNormalOwnColor now matches its retained Word capture.
Source/PDF bytes are unchanged; previous CLI/browser paint and guard totals are
historical for that case. Other import and inherited-only paths retain prior scope.

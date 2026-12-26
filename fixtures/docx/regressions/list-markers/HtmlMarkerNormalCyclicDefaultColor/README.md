# Document-default marker color after Normal's cyclic ancestry

For the existing entry-first list-cycle repair, Word discards a named Normal's
cyclic ancestry and uses document-default run color. It discards even a nearer
ancestor color or auto declaration before the repeated member. Normal's own
color/auto remains authoritative. The implementation keeps the stable-ID,
Normal selection/identity and list-definition-order boundaries, validating the
entire known ancestry before reading inherited declarations.

32 fresh synthetic DOCX/Word PDF pairs plus four reused source/PDF pairs cover
Normal self-cycles, cycles containing Normal, ancestor cycles of different
depths, RGB/auto/absent defaults, themes/endpoints, nearer ancestor color/auto,
own color/auto, flags/aliases, ancestor definition order and direct level,
paragraph-mark, selected-style and entry colors. Controls retain missing-ID
paint, reverse list-definition order and a local color before a dangling tail.
All 36 sources validate for Office2013 after compatibility processing. Four
font/color configurations and source XML immutability are tested.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 35 cases
match Word; one reverse-order import-repair guard retains existing marker paint.
Four prior guards are promoted with retained Word captures; earlier export and
browser evidence for those cases remains historical.

CLI comparisons allow only the exact outer marker foreground declaration to
change, preserving every other marker declaration and the rest of the HTML.
Plain HTML, Markdown and text must remain identical. Browser component PDFs
compare glyph/strike RGB and independent underlines on gray; whole-page layout
is outside that check. Only generic synthetic documents are submitted.

Final CLI checks: 432 target pairs, 100 rich marker-color-only changes and
332 unchanged; marker HTML identical across four rich revision modes. All
1,405 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 35 supported cases, including 23 visible fixes;
one reverse-order guard retains prior paint.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

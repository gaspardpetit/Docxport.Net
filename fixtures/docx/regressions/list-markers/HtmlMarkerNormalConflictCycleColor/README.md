# Document-default color after cyclic Normal in an identity conflict

For the existing entry-first list-cycle repair, Word discards cyclic ancestry
of the style named Normal and uses document-default run color, even when a
different flagged paragraph style has ID Normal and another explicit name/color.
Discard nearer ancestor color/auto declarations before a farther cycle too.
Normal's own declarations keep priority. Return the document default at the
existing cycle check and retain the concrete RGB/theme usability gate, stable-ID,
typed/ordinal lookup, identity selection and entry-definition-order boundaries.

34 fresh synthetic DOCX/Word PDF pairs plus three reused pairs cover Normal
self-cycles, cycles containing Normal, ancestor/list-cycle depths, RGB/auto/absent
defaults, theme base/endpoints, nearer color/auto, own declarations, flags/aliases,
ancestor order and direct/nearer overrides. Preserve already matching brown/white
ID paint, a local inherited color before a dangling tail and earlier missing-ID,
auto/absent-default, own-auto and reverse-order paint. All 37 sources validate
for Office2013 after compatibility processing. Four font/color configurations
and source XML immutability are tested.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 32 cases
match Word; five unsupported/import-repair guards retain previous paint. Three
earlier cyclic guards are promoted with retained Word PDFs; earlier export and
browser evidence for those sources is historical.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 444 target pairs, 96 rich marker-color-only changes and
348 unchanged; marker HTML identical across four rich revision modes. All
1,506 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 32 supported cases, including 24 visible fixes;
five guarded cases retain prior paint.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Named-Normal conflict cases promoted in HtmlMarkerNormalConflictAutomaticColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Missing/empty named Normal identity cases promoted in HtmlMarkerMissingIdNormalConflict
now match retained Word captures. Source/PDF bytes are unchanged; previous CLI/
browser paint and guard totals are historical for those cases. Other import
identity and definition-order boundaries retain their documented scope.

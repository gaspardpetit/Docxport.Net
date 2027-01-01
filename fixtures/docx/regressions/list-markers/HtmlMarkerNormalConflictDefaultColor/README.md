# Document-default color in a Normal identity conflict

For the existing entry-first list-cycle repair, Word uses document-default run
color when the style named Normal and its known acyclic ancestors have no color,
even if another flagged paragraph style has ID Normal and an explicit different
name/color. Read that default after the named Normal's ancestor lookup is
exhausted. Keep own/inherited declarations first and the existing stable-ID,
typed/ordinal lookup, cycle, identity and usable RGB/theme gates.

31 fresh synthetic DOCX/Word PDF pairs plus one reused pair cover ancestor/list
cycle depths, RGB/auto/absent defaults, unbased Normal, missing tails, flags/aliases,
ancestor order, theme base/endpoints, own/inherited declarations and direct
level/paragraph-mark overrides. Preserve existing matching brown/white ID paint.
Auto/absent defaults, inherited auto, cyclic ancestry, missing IDs and reverse
list order remain guarded. All 32 sources validate for Office2013 after
compatibility processing. Four font/color configurations and source XML
immutability are tested.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 26 cases
match Word; six unsupported/import-repair guards retain previous paint. The
earlier no-color guard is promoted with its retained Word PDF; earlier export
and browser evidence for that source is historical.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other marker declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 384 target pairs, 80 rich marker-color-only changes and
304 unchanged; marker HTML identical across four rich revision modes. All
1,477 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 26 supported cases, including 20 visible fixes;
six guarded cases retain prior paint.

Cyclic-Normal identity-conflict expectations promoted by
HtmlMarkerNormalConflictCycleColor using retained Word captures. Earlier
export/browser evidence for those sources is historical.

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

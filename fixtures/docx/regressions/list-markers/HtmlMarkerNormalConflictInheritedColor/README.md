# Inherited named-Normal color over a conflicting Normal ID

In the existing entry-first list-cycle repair, a flagged paragraph style with ID
Normal can have another explicit name while a different style is named Normal.
Word prefers a usable color inherited by the named Normal. Validate its entire
known ancestry before reading the nearest run/mark declaration, retaining own
declaration priority. Inherited lookup requires a stable ID and ordinal typed
paragraph-style lookup. A local color before a dangling tail matches Word.

The existing usable-color gate remains: auto, unsupported/unresolved colors,
missing IDs, cyclic ancestry and no inherited declaration retain ID fallback
paint. Intermediate theme arithmetic and other import-repair behavior remain
guarded. Earlier selection, type, identity and entry-definition-order boundaries
are unchanged; nearer selected-style, prefix, entry and direct overrides win.

37 fresh synthetic DOCX/Word PDF pairs and two reused pairs cover ancestor/list
cycle depths, RGB/auto, nearest run/mark and run-before-mark priority, compatibility
choices, theme base/endpoints, flags/aliases, ancestor order, ordinal IDs, missing
tails, own declarations, direct/nearer overrides and preservation guards.
37 sources validate for Office2013 after compatibility processing; two Word-
compatible style-mark cases allow only the existing narrow styles.xml
rPr-under-pPr/style schema exception. Four font/color configurations and source
XML immutability are tested.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 30 cases
match Word; nine unsupported/import-repair guards retain existing paint. One
earlier guarded source is promoted with its retained Word PDF; its earlier
export/browser evidence is historical. The other reused source preserves an
already correct inherited purple result.

CLI comparisons allow only the exact outer marker foreground declaration to
change. Every other marker declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent red underlines on gray; whole-page layout is
outside that check. Only generic synthetic inputs are submitted.

Final CLI checks: 468 target pairs, 96 rich marker-color-only changes and
372 unchanged; marker HTML identical across four rich revision modes. All
1,439 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 30 supported cases, including 24 visible fixes;
nine guarded cases retain prior paint.

The colorless acyclic identity-conflict case is promoted by
HtmlMarkerNormalConflictDefaultColor using its retained Word capture. Earlier
export/browser evidence for that source is historical.

Cyclic-Normal identity-conflict expectations promoted by
HtmlMarkerNormalConflictCycleColor using retained Word captures. Earlier
export/browser evidence for those sources is historical.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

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

# Marker color when Normal has no style ID

Word can repair an unambiguous style named Normal without a styleId and inherit
its marker color through fully resolved acyclic paragraph-style ancestors. Read
that known ancestry without rewriting source XML; use document-default run color
when no ancestor declares a color. Both ancestor definition orders are captured.

Absent IDs are covered here; empty IDs are additionally covered by
HtmlMarkerEmptyNormalIdColor. Keep duplicate Normal names, existing Normal IDs
(case-insensitive) guarded. Closed ancestor cycles are covered by
HtmlMarkerIdRepairClosedCycleColor; ordinary dangling references are covered by
HtmlMarkerIdRepairDanglingColor.
An unresolved reference can name the ID Word assigns during import and cannot
be treated as a safe dangling tail. Own declarations and direct/nearer overrides
retain their earlier priority. Preserve already correct implicit-black output
for inherited/default RGB black and theme shade-black, including an older
missing-ID document-default control.

42 fresh synthetic DOCX/Word PDF pairs plus one reused pair cover ancestor/list
cycle depths, RGB/auto, nearest run/mark priority, compatibility choices, themes
and endpoints, flags/aliases, both ancestor definition orders, ordinal IDs,
document defaults, own declarations, direct/nearer overrides and import guards.
41 sources validate for Office2013 after compatibility processing; two Word-
compatible style-mark cases allow only the existing narrow styles.xml
rPr-under-pPr/style schema exception. Four font/color configurations and source
XML immutability are tested.
The fixture precondition checks that the intended Normal/default ID is absent;
only the explicit blank-ID guard may contain an empty attribute.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 33 cases
match Word; ten import/unsupported guards retain previous marker paint. The
reused implicit-Normal-reference case preserves the earlier black-paint fix.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 516 target pairs, 88 rich marker-color-only changes and
428 unchanged; marker HTML identical across four rich revision modes. All
1,542 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 33 supported cases, including 22 visible fixes;
ten guarded cases retain prior paint.

The former blank-ID guard is promoted by HtmlMarkerEmptyNormalIdColor using
its retained Word capture. Earlier export/browser evidence and the original
case/guard totals for that source are historical.

The fully resolved cyclic-ancestor cases are promoted by
HtmlMarkerIdRepairClosedCycleColor using retained Word captures. Earlier export/
browser evidence and original case/guard totals for those sources are historical.

Ordinary dangling-reference cases are promoted by HtmlMarkerIdRepairDanglingColor
using retained Word captures. Other missing-ID guard descriptions and original
export/browser evidence for those sources are historical.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

The later usable duplicate Normal own-RGB case promoted in
HtmlMarkerUsableDuplicateNormalOwnColor now matches its retained Word capture.
Source/PDF bytes are unchanged; earlier CLI/browser paint and guard totals are
historical for that case. Other identity and definition-order paths remain guarded.

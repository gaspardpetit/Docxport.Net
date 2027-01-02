# Marker color when Normal's style ID is empty

Word repairs an unambiguous style named Normal with styleId="" like an absent
ID for the captured complete acyclic ancestor chains. Permit the same existing
fallback: nearest run/mark color, then document defaults. Keep exactly one Normal
name, no case-insensitive Normal-ID collision and typed/ordinal ancestor lookup.
Ambiguous identities stay guarded; closed ancestor cycles are covered by
HtmlMarkerIdRepairClosedCycleColor and ordinary dangling references by
HtmlMarkerIdRepairDanglingColor. Own/direct/nearer declarations retain priority. Preserve already correct
implicit-black output. Whitespace-only IDs remain outside this change.

42 fresh synthetic DOCX/Word PDF pairs and one reused pair cover ancestor/list
cycle depths, RGB/auto, nearest run/mark priority, compatibility choices, themes
and endpoints, flags/aliases, both ancestor definition orders, ordinal IDs,
document defaults, unbased Normal, own/direct/nearer overrides and import guards.
41 sources validate for Office2013 after compatibility processing; two Word-
compatible style-mark cases allow only the existing narrow styles.xml
rPr-under-pPr/style schema exception. Four font/color configurations and source
XML immutability are tested. Every fixture asserts its intended Normal/default
style ID exists and is empty.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 35 cases
match Word; eight unsupported/import guards retain previous paint. The earlier
blank-ID guard is promoted with its retained Word PDF; earlier export/browser
evidence for that source is historical.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 516 target pairs, 96 rich marker-color-only changes and
420 unchanged; marker HTML identical across four rich revision modes. All
1,584 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 35 supported cases, including 24 visible fixes;
eight guarded cases retain prior paint.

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

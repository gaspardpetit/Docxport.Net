# Closed ancestor cycles under missing or empty Normal IDs

Word discards a fully resolved ancestor cycle under an unambiguous Normal with
a missing/empty style ID, including nearer color/auto declarations, and uses
document-default run color. Discard the accumulated ancestry when repetition is
detected and use the existing common fallback. This also preserves the earlier
implicit-black output for repaired IDs. Stable-ID cycle behavior is unchanged.

Keep unique Normal identity, no Normal-ID collision and typed/ordinal lookup.
Exact implicit Normal references are covered by HtmlMarkerImplicitNormalCycleColor;
ordinary dangling references are covered by HtmlMarkerIdRepairDanglingColor.
Own/direct/nearer declarations retain priority; reverse list-definition order
retains its earlier guard.

47 fresh synthetic DOCX/Word PDF pairs plus four reused pairs cover missing and
empty IDs, ancestor/list-cycle depths, nearer color/auto, own declarations,
RGB/auto/absent defaults, theme base/endpoints, flags/aliases, ancestor order and
direct/nearer overrides. Controls preserve black RGB/theme/auto paint, missing
defaults, unresolved Normal references, dangling tails, identity collisions and
unsupported intermediate modifiers. All 51 sources validate for Office2013 after
compatibility processing. Four font/color configurations and source XML
immutability are tested. Fixtures assert whether the intended ID is absent or
explicitly empty.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 41 cases
match Word; ten unsupported/import guards retain earlier paint. Four previous
cyclic guards are promoted with retained Word PDFs; earlier export/browser
evidence for those sources is historical.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 612 target pairs, 104 rich marker-color-only changes and
508 unchanged; marker HTML identical across four rich revision modes. All
1,623 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 41 supported cases, including 26 visible fixes;
ten guarded cases retain prior paint.

The four exact implicit-Normal-reference guards are promoted by
HtmlMarkerImplicitNormalCycleColor using retained Word captures. Earlier export/
browser evidence and original case/guard totals for those sources are historical.

Ordinary dangling tails are promoted by HtmlMarkerIdRepairDanglingColor using
retained Word captures. Earlier unresolved-reference guard descriptions and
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

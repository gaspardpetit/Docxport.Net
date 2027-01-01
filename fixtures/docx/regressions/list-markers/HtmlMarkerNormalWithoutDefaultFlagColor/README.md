# Normal's own marker color without a paragraph-default flag

Word can use a style named Normal as the implicit paragraph default when no
paragraph default is flagged. The style's own color still supplies the existing
entry-first cycle fallback, whether its default flag is false or absent. If no
flagged paragraph default was found, look for a paragraph style with the reserved
Normal name (case-insensitive), then reuse the existing own-color reader.

Preserve explicit default selection, Normal identity checks, the entry-first
cycle-order boundary, nearer/entry declarations and run-before-mark priority.
Do not import inherited colors when Normal has no own declaration. Missing names,
ordinary custom names, alternate cycle repair, another explicit default,
selected-in-cycle and intermediate modifiers retain earlier paint. No shared
body/DOC/PDF helper or original local PDF/layout edits change.

35 fresh generic DOCX/Word PDF pairs plus four reused sources form 39 cases.
32 cases match Word; seven guards preserve earlier paint without claiming Word
correctness: ordinary custom name, absent own color, alternate order, missing
name, another explicit default, intermediate modifier and selected-in-cycle.
Reuse/promote the earlier flag-off Normal source with its retained Word PDF;
update its expectations in both earlier groups that exercise it. Earlier export/
browser evidence stays historical. Other controls preserve explicitly flagged
Normal-own color and Normal-prefix document defaults, alongside a cycle guard.

Fresh cases cover false/absent flags, prefix depths 1/2, cycles of one/two/three
styles, RGB/auto, own run/mark precedence, compatibility choice/fallback, theme
base/endpoints, nearer prefix/entry declarations, direct level/mark priority,
Normal aliases/casing, cyclic ancestry, Normal in the list cycle and unbased Normal.
Word opened read-only, exported PDFs and closed without saving repairs. Source/
PDF hashes, visible labels, glyph/strike RGB and independent red underline RGB
are recorded; rendered contact sheet inspected.

37 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 25 failures and 14 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Marker HTML must be identical
across rich revision modes for these untracked sources. Browser component PDFs
compare glyph/strike RGB and independent red underlines against Word on gray,
making white visible. Body/whole-page layout is outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 468 CLI pairs, 100 rich marker-color-only changes and 368
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 32 supported
cases, fixing 23 visible mismatches; seven guards preserve earlier paint.

All 1,221 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. No private input or content is submitted.

Follow-up: HtmlMarkerNormalOverCustomDefaultColor promotes explicit-other-default-guard
using retained Word evidence. Named Normal's own red wins over the ordinary
flagged custom default. Current comparisons are in the new group; counts and
export/browser records above remain historical. Existing Normal-ID priority
and other repair boundaries remain unchanged.

Follow-up: HtmlMarkerInheritedNormalFallbackColor promotes no-own-color-guard
using retained Word evidence: named Normal inherits purple from its acyclic
ancestry. Current comparisons are in the new group; counts and export/browser
records above remain historical. Cyclic ancestry and identity-conflict paint
remain guarded.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Reused cycle-source expectations now match retained Word captures through
HtmlMarkerOrdinaryCycleImportColor. Source/PDF bytes and locations are unchanged;
earlier CLI/browser evidence and guard totals for those reused cases are historical.

Implicit Normal cases promoted in HtmlMarkerImplicitNormalCycleFallback
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

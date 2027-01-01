# Normal's own fallback color with based or cyclic ancestry

Normal's own run/mark color does not depend on its basedOn chain. Word retains
that local color when an outside list paragraph with an uncolored cycle entry
falls back to Normal, even if Normal has ordinary, cyclic or missing ancestry.
Remove the unbased-only restriction from the existing entry-first fallback.
Read only Normal's own declarations; do not import its ancestors' colors.

Preserve nearer/entry colors, run-before-mark priority, the first-defined cycle
entry boundary, Normal identity checks and default selection. Ordinary custom
defaults, inherited colors without an own declaration, alternate cycle repair,
default flag off, selected styles inside a cycle and intermediate modifiers keep
their earlier paint. No shared body/DOC/PDF helper or original local PDF/layout
edits change.

35 fresh generic DOCX/Word PDF pairs plus six reused sources form 41 cases.
35 cases match Word; six guards preserve earlier paint without claiming Word
correctness: ordinary custom default, absent own color, alternate cycle order,
intermediate modifier, default flag off and selected-in-cycle. Reuse/promote two
based/cyclic Normal-own guards using retained Word PDFs; earlier export/browser
evidence stays historical. Other reused controls retain unbased Normal-own color
and Normal-prefix document defaults, alongside two guards.

Fresh cases cover prefix depths 1/2, list cycles of one/two/three styles paired
with based/cyclic Normal ancestry, RGB/auto, default run/mark priority, compatibility
choice/fallback, theme base/endpoints, nearer prefix/entry colors, direct level/
mark priority, Normal aliases, missing default base and Normal in the list cycle.
Word opened read-only, exported PDFs and closed without saving repairs. Source/
PDF hashes, visible labels, glyph/strike RGB and independent red underline RGB
are recorded; rendered contact sheet inspected.

39 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 28 failures and 13 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Marker HTML must be identical
across rich revision modes for these untracked sources. Browser component PDFs
compare glyph/strike RGB and independent red underlines against Word on gray,
making white visible. Body/whole-page layout is outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 492 CLI pairs, 112 rich marker-color-only changes and 380
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 35 supported
cases, fixing 26 visible mismatches; six guards preserve earlier paint.

All 1,184 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. No private input or content is submitted.

Follow-up: HtmlMarkerNormalWithoutDefaultFlagColor promotes the retained
flag-off Normal source using its Word evidence, when no paragraph default
is flagged. Current comparisons are in the new group; counts and export/
browser records above remain historical. Explicit default selection and
other repair boundaries remain unchanged.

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

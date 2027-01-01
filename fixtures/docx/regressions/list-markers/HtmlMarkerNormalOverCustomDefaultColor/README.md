# Named Normal fallback over an ordinary custom default

Word prefers the named Normal style's own color when an ordinary custom paragraph
style carries the default flag. The previous HTML marker resolver rejected that
custom default and emitted no fallback color. If the selected flagged default
has neither the existing Normal ID nor a reserved Normal name, look for a named
Normal paragraph style and reuse the own-color reader.

Preserve an already selected Normal identity, including existing Normal-ID
priority, and retain the entry-first cycle-order boundary. Nearer/entry colors,
run-before-mark priority and type filtering remain unchanged. No ancestor colors
are imported. Missing/custom/character Normal names, absent own color, alternate
repair, intermediate modifiers, selected-in-cycle and the existing ID-priority
case retain earlier paint. The ID-priority guard remains blue even though Word
uses red; this does not claim complete identity repair. No shared body/DOC/PDF
helper or original local PDF/layout edits change.

39 fresh generic DOCX/Word PDF pairs plus four reused sources form 43 cases.
35 cases match Word; eight guards preserve earlier paint without claiming Word
correctness. Reuse/promote the earlier explicit-other-default guard with its
retained Word PDF; earlier export/browser evidence stays historical. Other
controls preserve unflagged Normal-own and flagged Normal-own colors, alongside
a selected-in-cycle guard.

Fresh cases cover false/absent Normal flags, prefix depths 1/2, cycles of one/two/
three styles, RGB/auto, own run/mark priority, compatibility choice/fallback,
theme base/endpoints, nearer prefix/entry colors, direct level/mark priority,
Normal aliases/casing, cyclic ancestry, Normal in the list cycle, unbased Normal,
custom-default definition order and custom-default ancestry. Word opened read-only,
exported PDFs and closed without saving repairs. Source/PDF hashes, visible
labels, glyph/strike RGB and independent red underline RGB are recorded; rendered
contact sheet inspected.

41 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Marker HTML must be identical
across rich revision modes for these untracked sources. Browser component PDFs
compare glyph/strike RGB and independent red underlines against Word on gray,
making white visible. Body/whole-page layout is outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 516 CLI pairs, 108 rich marker-color-only changes and 408
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 35 supported
cases, fixing 25 visible mismatches; eight guards preserve earlier paint.

All 1,256 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. A strict cached comparison of all 516 target
pairs removes only the exact outer marker color declaration and preserves
every other marker declaration. No private input or content is submitted.

Follow-up: HtmlMarkerNamedNormalIdConflictColor promotes id-priority-guard
using retained Word evidence. Named Normal's concrete own color wins over
the flagged Normal ID with another explicit name. Current comparisons are
in the new group; counts and export/browser records above remain historical.
Inherited, auto and unsupported theme conflicts retain their prior paint.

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

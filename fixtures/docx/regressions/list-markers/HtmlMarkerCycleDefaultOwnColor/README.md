# Normal's own marker color after an uncolored cycle entry

A paragraph outside a cycle can reach a cycle entry with no color. In the captured
entry-first definition order, Word ignores deeper cycle colors and falls back to
the unbased Normal default's own color. The previous HTML marker resolver emitted
no color on this path. After exhausting closer and entry declarations, read the
first paragraph default's own run color, then its own mark color, when that style
is unbased Normal (by exact ID or reserved name).

Keep this fallback limited to cases where the entry is the first-defined cycle
member. Fresh Word captures show different definition orders retaining a deeper
purple color instead of Normal red. Moving Normal or the paragraph prefix alone
does not change the supported fallback. A custom default's own red is not the
Normal fallback: Word uses document defaults there. These paths retain earlier
paint, along with inherited/cyclic defaults, defaults without an own color,
flag-off defaults, selected styles inside the cycle and intermediate modifiers.
No shared body/DOC/PDF helper or original local PDF/layout edits change.

36 fresh generic DOCX/Word PDF pairs plus six reused sources form 42 cases.
32 cases match Word; ten guards preserve earlier paint without claiming Word
correctness: two selected-in-cycle cases, two alternate cycle orders, an ordinary
custom default, inherited/cyclic defaults, absent default color, default flag off
and one intermediate modifier. Reuse/promote two earlier deeper-cycle guards
using their retained Word PDFs; earlier export/browser evidence stays historical.
Other reused controls retain Normal-prefix document-default color and explicit
cycle-entry color, alongside the two selected-in-cycle guards.

Fresh cases cover prefix depths 1/2, cycles of one/two/three styles, RGB/auto,
missing/conflicting deeper colors, Normal aliases, default run/mark priority,
compatibility choice/fallback, theme base/endpoints, nearer prefix/entry colors,
direct level/mark overrides and definition-order boundaries. Word opened read-only,
exported PDFs and closed without saving repairs. Source/PDF hashes, visible labels,
glyph/strike RGB and independent red underline RGB are recorded; rendered contact
sheet inspected.

40 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 25 failures and 17 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Marker HTML must be identical
across rich revision modes for these untracked sources. Browser component PDFs
compare glyph/strike RGB and independent red underlines against Word on gray,
making white visible. Body/whole-page layout is outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 504 CLI pairs, 100 rich marker-color-only changes and 404
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 32 supported
cases, fixing 23 visible mismatches; ten guards preserve earlier paint.

All 1,148 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. No private input or content is submitted.

Follow-up: HtmlMarkerBasedNormalOwnColor promotes default-basedon-guard and
default-cycle-guard using retained Word evidence: Normal's own color survives
its base chain. Current comparisons are in the new group; counts and export/
browser records above remain historical. Inherited colors without a local
declaration and other cycle repair remain outside that follow-up.

Follow-up: HtmlMarkerNormalWithoutDefaultFlagColor promotes the retained
flag-off Normal source using its Word evidence, when no paragraph default
is flagged. Current comparisons are in the new group; counts and export/
browser records above remain historical. Explicit default selection and
other repair boundaries remain unchanged.

Document-default tail expectations promoted by HtmlMarkerNormalDocDefaultTailColor.
Retained Word captures remain authoritative; earlier export/browser evidence
for those promoted cases is historical.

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

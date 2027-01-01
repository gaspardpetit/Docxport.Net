# Named Normal own color over a conflicting Normal ID

Word uses the named Normal style's own color when the flagged paragraph default
has ID Normal but another explicit name. The previous HTML marker resolver kept
the ID style's blue. In the existing entry-first fallback, prefer the named
Normal declaration when it can emit a concrete RGB or supported theme color.

Preserve ID fallback paint when the named style has no own color, uses auto, or
has an unsupported theme transform. Those declarations cannot safely replace an
existing explicit color. Three Word-matching controls retain already correct
inherited purple, unsupported-theme white and auto black. Keep a flagged Normal
name, missing/blank flagged names, type filtering, nearer/entry declarations,
run-before-mark priority and cycle-order boundaries unchanged. No shared body/
DOC/PDF helper or original local PDF/layout edits change.

41 fresh generic DOCX/Word PDF pairs plus four reused sources form 45 cases.
37 cases match Word; eight guards preserve earlier paint without claiming Word
correctness: auto conflict, intermediate theme conflict, absent own color,
ordinary custom name, missing name, character Normal, alternate cycle order and
selected-in-cycle. Reuse/promote the earlier ID-priority guard with its retained
Word PDF; earlier export/browser evidence stays historical. Other controls
preserve ordinary-custom-default precedence and flagged Normal-own color,
alongside the cycle guard.

Fresh cases cover false/absent Normal flags, prefix depths 1/2, cycles of one/two/
three styles, RGB, own run/mark priority, compatibility choice/fallback, theme
base/endpoints, nearer prefix/entry colors, direct level/mark priority, aliases
and ordinal ID casing, cyclic ancestry, Normal in the list cycle, unbased Normal,
custom-default definition order/ancestry and already flagged Normal. Word opened
read-only, exported PDFs and closed without saving repairs. Source/PDF hashes,
visible labels, glyph/strike RGB and independent red underline RGB are recorded;
rendered contact sheet inspected.

43 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 27 failures and 18 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only the exact outer marker foreground color declaration may change. Marker HTML
must be identical across rich revision modes for these untracked sources. Browser
component PDFs compare glyph/strike RGB and independent red underlines against
Word on gray, making white visible. Body/whole-page layout is outside this
comparison. All submitted inputs are generic synthetic fixtures.

Target comparisons: 540 CLI pairs, 108 rich marker-color-only changes and 432
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 37 supported
cases, fixing 27 visible mismatches; eight guards and all three preservation
controls retain their earlier paint. Exact foreground-property removal preserves
every other marker declaration across all target pairs.

All 1,295 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. A strict cached comparison of all 540 target
pairs removes only the exact outer marker color declaration and preserves
every other marker declaration. No private input or content is submitted.

Inherited named-Normal identity-conflict expectations promoted by
HtmlMarkerNormalConflictInheritedColor using retained Word captures. Earlier
export/browser evidence for the promoted source is historical.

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

Named-Normal conflict cases promoted in HtmlMarkerNormalConflictAutomaticColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Implicit Normal cases promoted in HtmlMarkerImplicitNormalCycleFallback
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

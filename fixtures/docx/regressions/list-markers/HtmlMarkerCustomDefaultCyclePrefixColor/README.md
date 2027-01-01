# Custom-default marker colors before a cyclic style segment

Word retains colors declared on ordinary ancestors of a custom default paragraph
style before entering a cycle. The previous HTML marker resolver stopped at any
default style, losing this color. Allow ordinary custom-default prefixes through
the existing nearest-declaration and cycle-entry lookup, preserving run-before-mark
priority. Exact Normal IDs retain their document-default fallback.

Reserved Normal names on custom IDs require different Word repair. Fresh captures
show document-default brown for names Normal/normal/NORMAL, whereas custom names
retain ancestor blue, including a lowercase normal ID. Keep reserved-name default
styles guarded. A reserved name with the default flag off already rendered blue;
its paint remains unchanged and is explicitly not claimed Word-correct. Deeper
cycle repair and intermediate modifiers also remain guarded. No shared body/DOC/PDF
helper or original local PDF/layout edits change.

33 fresh generic DOCX/Word PDF pairs plus six reused sources form 39 cases.
33 cases match Word; six guards preserve prior paint without claiming correctness:
three reserved-name defaults, one reserved-name non-default, one deeper-cycle
case and one intermediate modifier. Reuse/promote three custom-default guards
from HtmlMarkerCyclicDefaultPrefixColor using their retained Word PDFs; earlier
export/browser evidence stays historical. Three other reused controls preserve
Normal document-default fallback, custom-default entry color and acyclic ancestry.

Fresh cases cover prefix depths 1/2, cycles of one/two/three styles, RGB/auto,
unknown styles, custom-default ancestors, nearest run/mark declarations, ancestor
run-before-mark priority, compatibility choice/fallback, theme base/endpoints,
direct level/mark priority, cycle-entry colors, default flag off and case-sensitive
style IDs. Word opened read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, visible labels, glyph/strike RGB and independent red underline
RGB are recorded; rendered contact sheet inspected.

36 sources validate after Office2013 compatibility processing. Three Word-compatible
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
revision modes per source. Browser components match Word for all 33 supported
cases, fixing 23 visible mismatches; six guards preserve earlier paint.

All 1,086 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. No private input or content is submitted.

Follow-up: HtmlMarkerReservedNormalPrefixColor promotes reserved-name,
reserved-name-lower, reserved-name-upper and reserved-name-flag-off using
retained Word evidence. Current comparisons are in that new group; counts and
export/browser records above remain historical. General fallback and deeper
cycle repair stay outside that follow-up.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Implicit Normal cases promoted in HtmlMarkerImplicitNormalCycleFallback
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

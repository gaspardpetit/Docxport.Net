# Document-default marker color at a cyclic Normal prefix

When Normal occurs before a cyclic segment and has no local color, Word drops
its cyclic ancestry and uses the document-default color. The old HTML marker
resolver guarded this entire path and rendered black. Return the document-default
color at this Normal boundary, preserving closer run/mark declarations and direct
level/paragraph-mark priority. Normal without an explicit default flag follows
the same rule in the retained Word captures.

A custom default paragraph style follows a different Word import rule: the fresh
cases retain the later ancestor's blue. Those cases preserve their earlier paint
and remain unsupported here. General cycle/default fallback, deeper cycle repair
and intermediate theme modifiers remain outside scope. No shared body/DOC/PDF
helper or original local PDF/layout edits change.

27 fresh generic DOCX/Word PDF pairs plus 14 reused sources form 41 cases.
37 cases match Word; four guards preserve earlier paint without claiming Word
correctness (three custom-default cases and one intermediate modifier).
Eleven previously guarded Normal-prefix sources are reused with their retained
Word PDFs. Historical export/browser evidence remains labeled in the earlier
groups; current comparisons are recorded here. Three reused controls retain
custom-default entry color, ordinary entry color and acyclic inheritance.

Fresh cases cover document-default RGB/auto/absent colors, unknown styles,
Normal ancestors/flags, cycles of one/two/three styles, theme base/endpoints,
compatibility choice/fallback, local run/mark precedence, nearer declarations
and direct level/mark overrides. Word opened read-only in a dedicated instance,
exported PDFs and closed without saving repairs. Source/PDF hashes, labels,
glyph/strike RGB and independent red underline RGB are recorded; rendered
contact sheet inspected.

39 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 25 failures and 16 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Marker HTML must be identical
across rich revision modes for these untracked sources. Browser component PDFs
compare glyph/strike RGB and independent red underlines against Word on gray,
making white visible. Body/whole-page layout is outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 492 CLI pairs, 100 rich marker-color-only changes and 392
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 37 supported
cases, fixing 23 visible mismatches; four guards preserve earlier paint.

All 1,051 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. No private input or content is submitted.

Follow-up: HtmlMarkerCustomDefaultCyclePrefixColor promotes custom-default,
custom-unknown and custom-ancestor using retained Word evidence. Current
comparisons are in that new group; counts and export/browser records above
remain historical. Reserved-name/default repair and deeper cycle paths stay
guarded.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

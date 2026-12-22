# Document-default marker colors for reserved Normal names

Word treats a style named Normal as a reserved style even when it has a custom
ID or the default flag is off/absent. At a cyclic prefix with no local color,
Word uses document defaults, rather than a later ancestor's blue. Apply the
existing exact Normal-ID fallback to case-insensitive Normal names too.

Preserve closer run/mark declarations, direct level/mark priority, ordinary
custom-default ancestry and the existing cycle-entry lookup. This is limited to
reserved names before a cyclic segment; general default/cycle fallback, deeper
repair and intermediate modifiers remain outside scope. No shared body/DOC/PDF
helper or original local PDF/layout edits change.

29 fresh generic DOCX/Word PDF pairs plus eight reused sources form 37 cases.
35 cases match Word; two guards preserve earlier paint without claiming Word
correctness (one deeper-cycle case and one intermediate modifier). Reuse/promote
four reserved-name guards from HtmlMarkerCustomDefaultCyclePrefixColor using
retained Word PDFs; earlier export/browser evidence stays historical. Other
reused controls preserve exact Normal-ID fallback, ordinary custom-default
ancestry and cycle-entry color, alongside the deeper-cycle guard.

Fresh cases cover reserved name capitalization, custom/lowercase IDs, default
flag on/off/absent, unknown styles, Normal-named ancestors, cycles of one/two/three
styles, document-default RGB/auto/absent values, theme base/endpoints, compatibility
choice/fallback, local run/mark precedence, nearer declarations and direct level/
mark overrides. Word opened read-only, exported PDFs and closed without saving
repairs. Source/PDF hashes, visible labels, glyph/strike RGB and independent red
underline RGB are recorded; rendered contact sheet inspected.

35 sources validate after Office2013 compatibility processing. Two Word-compatible
style-mark cases permit only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline: 23 failures and 14 passing controls.

CLI comparisons cover all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Marker HTML must be identical
across rich revision modes for these untracked sources. Browser component PDFs
compare glyph/strike RGB and independent red underlines against Word on gray,
making white visible. Body/whole-page layout is outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 444 CLI pairs, 92 rich marker-color-only changes and 352
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 35 supported
cases, fixing 21 visible mismatches; both guards preserve earlier paint.

All 1,117 prior rich HTML controls remain unchanged, as does the local-only
plain Markdown sequence/hash. No private input or content is submitted.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

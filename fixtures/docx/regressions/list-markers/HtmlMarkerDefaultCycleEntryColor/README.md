# Explicit marker color on an entry to a cycle containing a default style

Word retains the first cyclic style's own color when an ordinary paragraph style
outside the cycle inherits it, including when Normal or a custom default style
belongs to that cycle. The previous HTML marker lookup discarded this entry
color solely because a default/Normal style appeared somewhere in the cycle.
Remove that restriction; preserve nearest declarations and run-before-mark
priority. A self-cycle and cycles of two/three styles use the same entry rule.

Default/Normal prefix boundaries remain guarded, as do deeper cycle declarations
and general default-style fallback. Selected own colors, ordinary non-default
cycles, acyclic inheritance, document defaults and direct level/paragraph-mark
priority retain their earlier paths. No shared body/DOC/PDF helper or original
local PDF/layout changes are touched.

36 fresh generic DOCX/Word PDF pairs plus 6 reused controls form 42 cases. 36 cases
match Word; 6 guards preserve prior paint without claiming Word correctness.
Guards cover 3 prefix default/Normal paths, 2 deeper-cycle declarations and 1
intermediate modifier. Supported cases include entry/later Normal positions,
prefix depths 1/2,cycle lengths 1/2/3,custom default IDs,Normal without the default
flag,RGB/auto,nearest run/mark declarations,entry run-before-mark precedence,
compatibility choice/fallback,themes/endpoints and direct level/mark priority.

Word opened read-only in a dedicated instance, exported PDFs and closed without
saving repairs. Source/PDF hashes,labels,glyph/strike RGB and independent red
underline RGB are recorded in word-evidence.json; rendered contact sheet reviewed.
38 sources validate after Office2013 compatibility processing. 4 Word-compatible
style-mark cases allow only the existing narrow styles.xml rPr-under-pPr/style
schema exception. Four font/color configurations and source XML immutability
are tested. Baseline:26failures and 16passing controls.

The default-entry/default-later guards from HtmlMarkerCycleEntryColor are now
supported using their retained Word evidence. Historical CLI/browser records
remain labeled in that group; current comparisons are recorded here.

CLI comparisons exercise all four rich/plain revision modes plus Markdown/text.
Only outer marker foreground color may change. Browser component PDFs compare
glyph/strike RGB and independent red underlines against Word on gray, making
white visible. Marker HTML must match across rich revision modes for these
untracked sources. Body and whole-page layout are outside this comparison.
All submitted inputs are generic synthetic fixtures.

Target comparisons: 504 CLI pairs, 104 rich marker-color-only changes and 400
normalized outputs unchanged. Rich marker HTML is identical across all four
revision modes per source. Browser components match Word for all 36 supported
cases, fixing 24 visible mismatches; six guards preserve earlier paint.

All 1,023 prior rich HTML controls remain unchanged. The local-only plain
Markdown sequence/hash is also unchanged; no private input or content is
submitted.

Follow-up: HtmlMarkerCyclicDefaultPrefixColor promotes the cyclic Normal-prefix
guards using their retained Word evidence. Current comparisons are in that new
group; counts and export/browser records above remain historical. Custom default
prefixes, general fallback and deeper cycle repair remain guarded.

Document-default tail expectations promoted by HtmlMarkerNormalDocDefaultTailColor.
Retained Word captures remain authoritative; earlier export/browser evidence
for those promoted cases is historical.

Normal-interior expectations promoted by HtmlMarkerNormalCyclicDefaultColor.
Retained Word captures remain authoritative; earlier export/browser evidence
for that case is historical.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

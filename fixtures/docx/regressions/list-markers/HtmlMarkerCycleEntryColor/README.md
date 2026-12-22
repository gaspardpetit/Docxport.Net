# Marker color inherited from a cycle entry

When an ordinary paragraph style outside a cycle inherits from its first style,
Word retains that entry style's own color. Previously the HTML marker resolver
stopped before the entire cyclic segment and lost that declaration. Read the
entry's own run color, then its own mark color, after nearer declarations have
been exhausted. Do not import declarations from deeper cycle members.

Default/Normal styles in the prefix or cyclic segment retain the previous
behavior. Fresh Word captures show different default import rules. Selected
own colors, prefix colors, direct level and paragraph-mark priority, ordinary
acyclic inheritance and document-default fallback retain their earlier paths.

The matrix contains32 fresh generic DOCX/Word PDF pairs and4 reused sources:
selected own run/mark colors, an acyclic ancestor, and the formerly guarded
cycle-entry case from `HtmlMarkerColorBeforeCycle`.28 cases match Word;8 guards
preserve earlier paint without claiming Word correctness. Guards cover six
default/Normal paths, one deeper cycle member and one intermediate modifier.

Supported cases include prefix depths1/2, cycles1/2/3, RGB/auto, nearest run/mark
priority, entry run-before-mark precedence, compatibility choice/fallback,
theme base/endpoints, direct level/paragraph-mark priority, a conflicting deeper
cycle color and reversed style definition order. Word opened read-only in a
dedicated instance, exported PDFs and closed without saving source repairs.
Source/PDF hashes, visible labels, glyph/strike RGB and independent red underline
RGB are recorded in `word-evidence.json`.

32 sources validate without errors after Office2013 compatibility processing.
Four Word-compatible style-mark sources use the existing narrow schema exception
for styles.xml rPr under pPr/style; all other errors fail. The tests exercise
four independent font/color configurations and verify source XML immutability.

CLI comparisons cover rich/plain HTML in all four revision modes, plus Markdown
and text. Only the outer marker foreground declaration may change. Browser
component PDFs compare glyph/strike RGB and independent red underlines with Word
on gray, making white visible. Rich marker HTML must be identical across all four
revision modes for these untracked sources. Body formatting and whole-page layout
are outside this comparison. No shared body/DOC/PDF helper or local PDF/layout
work changes. All committed inputs are generic synthetic fixtures.

Export comparisons:432 target pairs,76 rich marker-color-only changes and356
normalized outputs unchanged.993 prior rich HTML controls remain identical.
28 supported browser cases match Word, correcting17 visible mismatches;8 guards
preserve prior paint. The local-only plain Markdown sequence/hash is checked
separately; no private inputs or content are submitted.

Follow-up: HtmlMarkerDefaultCycleEntryColor promotes default-entry-guard and
default-later-guard to supported explicit blue entry declarations using the
retained Word captures. Counts and CLI/browser records above describe the
original submission; current comparisons for these cases are in the new group.
General default fallback, prefix boundaries and deeper cycle members remain
guarded.

Follow-up: HtmlMarkerCyclicDefaultPrefixColor promotes the cyclic Normal-prefix
guards using their retained Word evidence. Current comparisons are in that new
group; counts and export/browser records above remain historical. Custom default
prefixes, general fallback and deeper cycle repair remain guarded.

Follow-up: HtmlMarkerCycleDefaultOwnColor promotes the entry-first deeper-cycle
guard using retained Word evidence: the marker uses unbased Normal's own red,
not the deeper purple. Current comparisons are in the new group; counts and
export/browser records above remain historical. Alternate cycle orders and
general default/cycle repair remain outside that follow-up.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

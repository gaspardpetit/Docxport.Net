# Marker colors declared before a cyclic style segment

A style chain can have ordinary ancestors before entering a cycle. Word keeps
colors declared on those ancestors, but the previous marker resolver discarded
the entire chain on finding any cycle. Record each style's first index, locate
the start of the cyclic segment, and read declarations only before that index.
Nearest style and own-run-before-own-mark precedence remain unchanged.

This deliberately stops short of general Word graph repair. Declarations inside
the cyclic segment, intermediate modifiers, and default/Normal boundaries still
retain earlier paint. In a cyclic chain, a default/Normal style without a local
color stops the new prefix lookup; Word does not use its basedOn color like an
ordinary ancestor. A local color found before that boundary still wins. Ordinary
acyclic inheritance and document-default fallback retain their original path.

The matrix has30 fresh generic DOCX/Word PDF pairs and3 reused controls.26 cases
are supported, covering different prefix/cycle lengths, RGB/auto, nearest-style
priority, own run/mark priority, compatibility choice/fallback, themes/endpoints,
direct level/paragraph-mark precedence, and color before a default-style cycle.
Seven guards cover four default/Normal paths, two declarations inside the cycle,
and one intermediate modifier. They are explicitly not claimed to match Word.

Word was opened read-only in a dedicated instance and exported without saving
repairs. Source/PDF hashes, visible labels, glyph/strike RGB and independent red
underline RGB are recorded. The reused selected-own-run, selected-own-mark and
ordinary-ancestor controls stay in their original fixture groups.

SDK validation uses Office2013 compatibility processing.29 sources validate
without errors;4 Word-compatible style-mark sources use the existing narrow
styles.xml rPr-under-pPr/style exception. Every other error fails. Tests cover
four color configurations and source XML immutability. Baseline:19 failures and
14 passing controls.

CLI checks all four revision modes in rich/plain HTML plus Markdown and text.
Only marker foreground color may change; removing that declaration must recover
original HTML. Marker HTML is identical across rich revision modes for these
untracked sources. Browser components compare glyph/strike RGB and independent
red underline RGB with Word against gray, making white visible. Whole-page
layout and body formatting are outside scope. No body/DOC/PDF helper or local
PDF/layout work changes. No general OOXML-conformance claim is made.

Final comparisons:396 target CLI pairs,76 rich marker-color-only changes and
320 normalized outputs unchanged.964 earlier rich HTML controls and the
local-only sequence/hash remain unchanged.26 supported browser cases match
Word, correcting17 visible mismatches;7 unsupported guards preserve prior paint.
Rich marker HTML is identical across all four revision modes for each source.

Follow-up: `HtmlMarkerCycleEntryColor` promotes `cycle-entry-guard` to a supported
blue declaration on the cycle entry. Its expectation now matches the retained
Word capture. The CLI/browser records and counts above describe the original
prefix-only submission; current comparisons for this case are in the new group.
Deeper cycle members and default/Normal repair remain guarded.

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

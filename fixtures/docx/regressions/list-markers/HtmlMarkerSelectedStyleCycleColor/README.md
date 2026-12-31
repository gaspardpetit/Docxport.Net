# Selected-style marker color before cyclic inheritance

Word keeps the selected paragraph style's own run-color declaration even when
its basedOn chain contains a cycle. Previously, the HTML marker resolver checked
the whole chain first and discarded that declaration on detecting a cycle.
Read the selected style's own run color before traversing its ancestors. The
normal color precedence and the existing cycle guard then stay in place.

Only that local run declaration is newly supported. Inherited cycle colors,
cycle-style mark declarations without an own run color, and intermediate
tint/shade calculations remain on their earlier guarded paths. This is bounded
Word-compatible import behavior, not a claim that cyclic styles satisfy all
OOXML conformance requirements or that general Word style repair is replicated.
Body-run formatting and PDF/layout helpers are unchanged.

The matrix has27 new generic sources/fresh Word PDFs and3 reused cycle controls
from HtmlMarkerGlyphStyleColor. It includes one-, two- and three-style cycles,
RGB, auto, Normal/default fallback, unknown paragraph style, theme/cache colors,
tint/shade endpoints, compatibility choice/fallback and direct level/mark
precedence. Contrasting default colors distinguish local color from fallback.
The own-color case already in the earlier group is reused without duplication.

All sources validate through the Office2013 SDK profile after compatibility
processing. Tests exercise four HTML color option combinations and source XML
immutability. The baseline has22 failing cases and8 passing controls.

The Word manifest records source/PDF hashes, visible labels, glyph/strike RGB
and independent red underline RGB.27 cases are supported;3 guards (two inherited
cycles and one intermediate theme modifier) preserve their previous paint and
are explicitly excluded from claims of matching Word. Cycles were opened
read-only in a dedicated Word instance and exported without saving repairs.
Representative rich HTML pairs are retained in baseline/ and html/.

CLI comparisons cover all four revision views in rich/plain HTML plus Markdown
and text. Removing marker foreground color must recover identical original
HTML, and every other output mode stays unchanged. Rich marker HTML must also
be identical across the four revision modes for these untracked sources.
Browser components compare glyph/strike RGB and independent underline RGB with
Word on gray to make white visible; whole-page layout is outside scope.

Final comparisons:360 target CLI pairs,88 rich HTML marker-color-only changes
and272 normalized outputs unchanged.907 earlier rich HTML controls and the
local-only sequence/hash remain unchanged.27 supported browser cases match
Word, correcting18 visible mismatches;3 unsupported guards remain unchanged.
Rich marker HTML is identical across all four revision modes for each source.

The later HtmlMarkerSelectedMarkCycleColor follow-up also handles the selected
style's own mark declaration before a cyclic chain, after its own run color.
The original captures and counts above remain historical; inherited cycle
colors and intermediate modifiers are still guarded.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Reused cycle-source expectations now match retained Word captures through
HtmlMarkerOrdinaryCycleImportColor. Source/PDF bytes and locations are unchanged;
earlier CLI/browser evidence and guard totals for those reused cases are historical.

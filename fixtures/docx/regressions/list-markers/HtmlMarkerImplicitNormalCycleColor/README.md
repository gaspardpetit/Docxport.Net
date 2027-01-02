# Exact Normal references during missing/empty-ID repair

For an unambiguous style named Normal with a missing/empty ID, Word assigns the
reserved Normal identity. An exact basedOn="Normal" reference closes the cycle
through that style even though the original XML has no matching ID. Discard the
accumulated ancestry and use the existing document-default/implicit-black path.
Own declarations retain priority. No source IDs or references are rewritten.

Keep the existing identity uniqueness/no-ID-collision checks, typed/ordinal lookup
and repair bounds. Only the exact reserved reference is recognized: lowercase
normal retains ancestor color in Word and is covered by HtmlMarkerIdRepairDanglingColor,
along with other ordinary dangling references. Ambiguous identities, unsupported
modifiers and reverse list order keep prior marker paint. Existing resolved
cycles and already correct black remain intact.

52 fresh synthetic DOCX/Word PDF pairs plus six reused pairs cover direct and
multi-ancestor implicit cycles, missing/empty IDs, depths/list cycles, RGB/auto/
absent defaults, theme base/endpoints, nearer color/auto, own declarations,
flags/aliases, both ancestor orders, custom styles (including black ancestors)
and direct/nearer overrides. All 58 sources validate for Office2013 after
compatibility processing. Four font/color configurations and source XML
immutability are tested. Fixture preconditions distinguish absent and empty IDs.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 51 cases
match Word; seven unsupported/import guards retain previous paint. Four prior
implicit-cycle guards are promoted with retained Word PDFs; earlier export and
browser evidence for those sources is historical. Two reused controls preserve
an already resolved cycle and the original implicit-reference black result.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 696 target pairs, 136 rich marker-color-only changes and
560 unchanged; marker HTML identical across four rich revision modes. All
1,668 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 51 supported cases, including 34 visible fixes;
seven guarded cases retain prior paint.

The lowercase-reference case is promoted by HtmlMarkerIdRepairDanglingColor
using its retained Word PDF; prior export/browser evidence and guard totals
for that source are historical.

Ordinary dangling tails are promoted by HtmlMarkerIdRepairDanglingColor using
retained Word captures. Earlier unresolved-reference guard descriptions and
export/browser evidence for those sources are historical.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

The later usable duplicate Normal own-RGB case promoted in
HtmlMarkerUsableDuplicateNormalOwnColor now matches its retained Word capture.
Source/PDF bytes are unchanged; earlier CLI/browser paint and guard totals are
historical for that case. Other identity and definition-order paths remain guarded.

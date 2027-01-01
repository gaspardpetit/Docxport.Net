# Paragraph-style/default colors on HTML list markers

These 113 generic sources have matching accepted-view Word PDFs under
`truth/pdf-word/regressions/list-markers/HtmlMarkerGlyphStyleColor/source/`.
Three cases also retain rejected-view Word PDFs. The manifest records hashes,
labels, glyph/body/decoration colors, CLI comparisons and browser components.

After direct numbering-level and paragraph-mark declarations, use the nearest
paragraph style's own run color, then that style's mark color, then ancestors,
then document run defaults. Select declarations before resolving values: auto
and unsupported theme values block further inheritance. Missing/wrong-type
paragraph-style references use the explicit default paragraph style; a missing
parent terminates that chain and falls through to document defaults. Body-run
formatting is unchanged.

95 accepted-mode cases gain marker color; 13 supported controls stay unchanged.
Five guards preserve existing paint: three cyclic-style cases, one intermediate
modifier, and one paragraph-style-change-history case. Their accepted output
is not claimed to match Word. The style-history guard retains Word-correct black
rejection; per-view paragraph-style history is a separate path. Split formatting
history still preserves prior paint instead of applying shared style color to
both views. Rejected mark-format history can inherit style when its previous
color is absent, while an explicit prior black declaration remains authoritative.

Ordinary sources validate against Office 2013 after compatibility processing.
Four Word-compatible style-mark cases deliberately contain w:style/w:pPr/w:rPr,
which Word accepts but the strict schema rejects. Tests allow only the recorded
style-part rPr exception at that location; all other validation errors fail.
Word's own run color wins over its style mark when both occur in correct order.
The marker-only reader handles unknown-element mark properties without changing
source XML or the default body-run resolver.

Coverage includes three marker formats, six underline styles plus disabled,
independent strikes, RGB/base themes/endpoints, style chains/defaults, auto,
compatibility choices around style colors or entire run properties, direct-level/
mark precedence, missing references, type mismatches and formatting history.
Four HTML option combinations and source immutability are checked. Marker glyphs
and strike strokes share color; explicit red underline remains independent.

CLI checks reuse 780 earlier decoration inputs and add rich rejected-history
comparisons. Only rich HTML marker color may change; plain HTML, Markdown and
text remain byte-identical. Four representative rich HTML pairs are retained
with LF hashes. Browser components use Arial 12pt on gray to show white paint;
exact geometry and whole-page layout are outside scope. Local PDF/layout work
is untouched. General tint/shade arithmetic and the guarded inheritance paths
remain deferred.

Review regression coverage adds four further sources and Word PDFs, recorded in
`review-word-evidence.json`: document run defaults with no style definitions,
an unknown style reference, a wrong-type character reference, or only a
non-default paragraph style and no selected style. Word displays blue markers
in all four. These tests reuse the four HTML option/schema/immutability checks;
they failed before removing the early return for an absent selected style.
The original 113-case CLI/browser comparison counts above exclude these four
additional review cases.

Two more review sources, `style-case-distinct-parent` and
`style-case-distinct-own`, use separate paragraph style IDs `Main` and `main`.
Word shows blue markers with inherited and own color respectively, against red
document run defaults. Cycle detection uses ordinal case-sensitive IDs to match
style lookup; genuine-cycle guards remain in the original matrix. The six
review sources now have 36 CLI pairs: six rich HTML marker-color-only changes
and 30 byte-identical other outputs, separately recorded in review evidence.

The `style-history-deferred` accepted-view guard is superseded by the
HtmlMarkerStyleColorHistory follow-up. Its original captured manifest and
default inline test retain their historical paint. Explicit accepted-mode
coverage now expects blue; rejected and split output remain unchanged. The
new group contains fresh accepted/rejected Word and CLI/browser comparisons.

The inline follow-up also supersedes the default-inline paint for the
style-history-deferred case. Its currentExpectedCssColor is blue, confirmed
by the new markup Word capture in HtmlMarkerStyleColorHistory. The original
manifest CLI/browser captures remain historical; rejection/split are unchanged.

The later HtmlMarkerSplitColor group supersedes shared-paint history guards
for shared paragraphs whose marker identities and direct numbering snapshots
match. Its supplemental manifest reuses the original Word PDFs by hash and
records new per-view split comparisons. Historical captures above are retained.

The selected-style cycle follow-up supersedes the style-cycle-own guard:
currentExpectedCssColor is green, confirmed by the reused Word PDF and fresh
HtmlMarkerSelectedStyleCycleColor controls. The other cyclic inheritance guards
remain unchanged. Earlier CLI/browser records stay historical.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Ordinary-cycle cases promoted in HtmlMarkerOrdinaryCycleImportColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Six existing inline cases have explicit source/Word PDF hashes in
[inline-word-evidence.json](inline-word-evidence.json). Their original captures and
source bytes are retained; this completes metadata ownership for the closing inventory.

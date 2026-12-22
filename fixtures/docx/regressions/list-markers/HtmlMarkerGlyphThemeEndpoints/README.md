# Theme modifier endpoints on marker glyphs

These 30 generic DOCX sources have matching Word-exported PDFs under
`truth/pdf-word/regressions/list-markers/HtmlMarkerGlyphThemeEndpoints/source/`.
The manifest records source/PDF hashes, Word labels and colors, CLI comparisons,
and browser component captures.

There are 21 supported endpoint cases and nine intermediate-modifier guards.
Endpoints cover themeTint/themeShade 00 and FF, primary, mixed, gray and near-gray
themes, conflicting RGB caches, and all four simultaneous 00/FF combinations.
Word paints 00 tint white, 00 shade black, and FF identity. FF tint is inactive,
so shade 00 still paints black. Tint 00 wins over shade 00, FF, or 80. Tint 80
with shade 00/FF and tint FF with shade 80 remain explicit intermediate guards.

Glyphs and their independent strike strokes use the resolved color; explicit
red underlines stay red and body text stays black. EmitRunColor controls this
independently of font emission. Rich/plain presets and both option overrides
are tested, with Office 2013 schema validation and source XML immutability.

The endpoint resolver shares the existing marker-underline endpoint rule.
It performs no HLS calculation and preserves the shared body/PDF helper and
body-run mapping/cache policy. The nine intermediate cases keep black HTML
output, differ from Word, and are excluded from supported-color claims. General
tint/shade arithmetic and foreground inheritance remain separate work.

Only rich HTML glyph color changes. Plain HTML, Markdown and text stay
byte-identical to main. CLI controls reuse 643 earlier decoration inputs across
eight groups without duplicating their sources/PDFs. Four representative rich
HTML baseline/current pairs are retained with LF-normalized hashes.

Browser components use Arial 12pt with a gray background so white glyph/strike
paint is visible. They compare glyph and strike RGB with Word and retain the
independent red underline and nine known intermediate guards. Exact geometry
and whole-page layout are outside scope. The separate local PDF/layout work is
untouched.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

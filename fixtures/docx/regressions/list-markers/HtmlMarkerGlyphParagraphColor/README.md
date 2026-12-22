# Paragraph-mark colors on HTML list markers

These 107 synthetic DOCX sources have matching Word-exported accepted-view PDFs
under `truth/pdf-word/regressions/list-markers/HtmlMarkerGlyphParagraphColor/source/`.
Two formatting-history cases also have rejected-view PDFs under `rejected/`.
The manifest records source/PDF hashes, colors, labels, CLI comparisons and browser
components. Sources validate against Office 2013 after compatibility processing
and remain unchanged during export.

A numbering-level color declaration wins, including auto, themeColor=none and
unsupported intermediate theme modifiers. Select the declaration before resolving
its value. Without a level declaration, Word takes direct paragraph-mark color;
formatting the body text alone does not recolor the marker. Cases include RGB,
base themes, endpoints, near caches, a cyclic mapping, three marker formats, six
underline styles plus disabled underline, strikes, RTL, tables, and compatibility
choices around either the color property or the whole mark run-properties node.

Default/accepted views use current mark formatting. RejectChanges reads the prior
mark run properties from rPrChange, including an absent previous color (which must
not fall back to the current color). Two dedicated rejection cases protect this.
SplitChanges currently shares marker CSS across views, so formatting-history cases
retain their previous paint; per-view split history remains separate work. Two
regression tests explicitly protect that behavior.

There are 93 accepted-mode rich-HTML color changes, 12 supported unchanged controls,
and two intermediate-modifier guards. The guards preserve black HTML despite Word
painting light green; they are excluded from matching-Word claims. Style/default
color inheritance and general tint/shade arithmetic remain separate paths.

EmitRunColor controls marker paint independently of font emission. Four option
combinations are tested. Marker glyphs and strike strokes share the resolved color;
explicit red underlines and body-run colors remain independent. Plain HTML,
Markdown and text must stay byte-identical to main. CLI checks reuse 673 earlier
inputs without duplicating their sources/PDFs and add rich rejection checks for
the two history cases. Four rich HTML before/after pairs are retained with LF hashes.

Browser components use Arial 12pt and gray background (white glyphs stay visible).
They compare glyph/strike RGB and underline hue with Word. Exact geometry and
whole-page layout are outside scope. Four existing file-sample_1MB goldens add only
six explicit black marker colors each, preserving EOF. Fresh Word and the existing
committed Word PDF both confirm all six bullets black; sampleBlackMarkerControl
records that evidence. The separate local PDF/layout checkout is untouched.

The later HtmlMarkerSplitColor group supersedes shared-paint history guards
for shared paragraphs whose marker identities and direct numbering snapshots
match. Its supplemental manifest reuses the original Word PDFs by hash and
records new per-view split comparisons. Historical captures above are retained.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

# Selected-style mark color before cyclic inheritance

Word retains the selected style's own mark-color declaration even when its
basedOn chain contains a cycle. The previous local-color fix covered only the
selected style's run color. Reuse a marker-specific local declaration reader
before traversing the chain: own run color first, then own mark color. The same
reader preserves that precedence in ordinary acyclic inheritance. Inherited
cycle colors and intermediate modifiers remain guarded.

The matrix contains30 new synthetic DOCX sources/fresh Word PDFs and4 reused
controls from HtmlMarkerGlyphStyleColor.31 supported cases cover self/two/three-
style cycles, a separate cyclic ancestor, Normal/default and unknown-style
fallback, RGB/auto, theme caches/endpoints, compatibility choice/fallback,
run-font properties without a run-color declaration, and level/mark/run color
precedence. Three retained-paint guards (two inherited cycles and one intermediate
modifier) are not claimed to match Word. Existing run-color and noncyclic mark
controls remain unchanged.

Word-compatible style marks use w:style/w:pPr/w:rPr. Word accepts this location,
but the strict SDK schema rejects it.31 sources use the existing narrow exception;
3 ordinary controls validate without errors. Tests validate through Office2013
with compatibility processing and permit only the recorded style-part rPr error
under pPr/style (or the same rPr node). Any other error fails. Four HTML color
option combinations and source XML immutability are checked. The full matrix's
baseline has23 failures and11 passing controls.

Word was opened in a dedicated invisible instance, sources read-only, and PDFs
exported without saving repairs. The manifest records source/PDF hashes, labels,
glyph/strike RGB and independent red underline RGB. The four older sources and
PDFs are reused by path/hash; no copies are added. The runtime helper clones
unknown color attributes for reading and never rewrites style XML.

The CLI matrix covers all four revision modes in rich/plain HTML plus Markdown
and text. Rich marker HTML is identical across modes for these untracked
fixtures; removing marker color must recover original HTML, with every other
mode unchanged. Browser components isolate Arial12pt markers against gray so
white paint is visible, checking glyph/strike and independent underline RGB.
Whole-page layout and body formatting are outside the comparison. Representative
HTML pairs are retained in baseline/ and html/. No body, DOC or PDF color resolver
or local PDF/layout work changes, and there is no general style-repair or
universal OOXML-conformance claim.

Final comparisons:408 target CLI pairs,92 rich marker-color-only changes and
316 normalized outputs unchanged.933 earlier rich HTML controls and the
local-only sequence/hash remain unchanged.31 supported browser cases match
Word, correcting19 visible mismatches;3 unsupported guards preserve prior paint.
Rich marker HTML is identical across all four revision modes for each source.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Reused cycle-source expectations now match retained Word captures through
HtmlMarkerOrdinaryCycleImportColor. Source/PDF bytes and locations are unchanged;
earlier CLI/browser evidence and guard totals for those reused cases are historical.

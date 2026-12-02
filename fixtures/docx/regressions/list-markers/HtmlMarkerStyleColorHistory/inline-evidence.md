# Inline paragraph-style history colors

The inline follow-up removes only the InlineChanges exclusion from the marker
style-color fallback. It uses the current paragraph style in the final inline
view. Rejection still uses previous style properties, and split-mode style
history retains its guard. Direct level and paragraph-mark colors, including
mark run-property history, remain authoritative.

`inline-word-evidence.json` reuses eleven sources from this group and
`HtmlMarkerGlyphStyleColor/source/style-history-deferred.docx`; no source is
duplicated. Twelve new Word PDFs are under the matching truth group `inline/`.
Sources open read-only; no revisions are accepted/rejected or saved. Word's
redundant same-style revision disappears in memory; all other captures retain
revisions. Source hashes agree with the existing committed sources.

Capture explicitly uses [final revision view](https://learn.microsoft.com/en-us/office/vba/api/word.wdrevisionsview),
[inline revision display](https://learn.microsoft.com/en-us/office/vba/api/word.wdrevisionsmode),
[ShowFormatChanges](https://learn.microsoft.com/en-us/office/vba/api/word.view.showformatchanges)
and [export with markup](https://learn.microsoft.com/en-us/office/vba/api/word.wdexportitem).
View settings are restored before closing the owned Word instance. The manifest
records effective view flags, retained revision counts, source/PDF hashes,
list strings and glyph/strike/underline RGB. Every marker and strike uses the
current style color; direct red underline paint stays independent.

Current tests read inline expectations from this new capture, while preserving
the original word-evidence.json CLI/browser records as historical evidence.
The earlier default-inline style-history guard uses currentExpectedCssColor
for its new expected color; its original captured records remain intact.
Nine checks fail before the change (eight case/view combinations, including
one also exercised by the explicit history-mode test); the full focused suite
passes afterward across color options, schema and source immutability checks.

The new CLI matrix covers inline/accept/reject/split in rich/plain HTML,
rich/plain Markdown, and accepted/rejected text:144 pairs, eight rich inline
marker-color-only changes and136 unchanged LF-normalized outputs. Browser
components match Word in12 inline cases, fixing seven visible mismatches; the
other change makes previously implicit black explicit. Glyph and strike RGB
and independent red underline RGB are verified. Whole-page layout and revision
annotation typography are outside these comparisons. Representative inline
HTML pairs are retained in inline-baseline/ and inline-html/.

Reused inline controls add898 comparisons, all unchanged after LF normalization.
The separate local-only sequence/hash is unchanged. All source fixtures remain
in their original groups; the twelve markup PDFs and supplemental manifest are
the only new Word evidence. The accepted/rejected PDFs are reused as controls.

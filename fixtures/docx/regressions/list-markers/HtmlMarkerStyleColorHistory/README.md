# Paragraph-style history colors on HTML list markers

Eleven synthetic DOCX sources have accepted and rejected Word PDFs under
`truth/pdf-word/regressions/list-markers/HtmlMarkerStyleColorHistory/`.
Word opened each source read-only and accepted or rejected all revisions in
memory before exporting; the sources were not rewritten by Word.

When marker color falls through direct numbering-level and paragraph-mark
properties, accepted output uses the current paragraph style. Rejected output
uses the previous style in `w:pPrChange/w:pPr`. An absent previous style selects
the default paragraph style, then document run defaults; it does not reuse the
current style. Auto remains an authoritative declaration. Existing level and
mark precedence also applies when style and mark histories coexist.

Split/inline output still shares marker CSS between views and retains its previous
paint. Their control views are checked but are not claimed to match
both Word views. This change affects HTML marker foreground color only.

Coverage includes style-to-style, adding/removing an explicit style, unknown
previous style, document defaults, current/prior auto, unchanged style within
a property revision, level/mark precedence and combined mark/style histories.
All sources validate against Office 2013; tests cover accept/reject/split/inline with
four color option combinations and source XML immutability. The original
valid-source baseline has 15 failing accept/reject/split view cases, with 18 passing controls. Inline
controls are additionally checked against the preserved paint.

The evidence manifest records source/Word hashes, labels and RGB, twelve CLI
modes per source and isolated browser components for both Word views. The
22 browser views verify marker/strike RGB and independent red underline RGB;
12 baseline views have visible color mismatches. Three further CLI changes
make previously implicit black explicit. Representative accepted/rejected
HTML pairs are retained in `baseline/` and `html/` with manifest LF hashes.
Whole-page layout, body formatting, PDF output and split-view history are
outside the change.

Across the new matrix there are 132 CLI pairs: 15 marker-color-only changes
and 117 unchanged LF-normalized outputs. The 22 inline/plain-inline pairs are
also byte-identical. Reused controls add 899 accepted HTML pairs: one existing
accepted-style-history guard is corrected, and 898 normalized outputs match.
The separate local-only sequence regression remains unchanged.

## Inline follow-up

The earlier inline guard and comparison counts above describe the original
accepted/rejected-history PR. The subsequent inline fix uses current style
color in InlineChanges; split output remains guarded. See
[inline evidence](inline-evidence.md) and `inline-word-evidence.json` for fresh
Word markup PDFs and the current expectations, without replacing historical
captures.

The later HtmlMarkerSplitColor group supersedes shared-paint history guards
for shared paragraphs whose marker identities and direct numbering snapshots
match. Its supplemental manifest reuses the original Word PDFs by hash and
records new per-view split comparisons. Historical captures above are retained.

# Per-view HTML marker colors in split output

Sixteen generic synthetic sources and their32 accepted/rejected Word PDFs are
reused from their existing fixture groups. `word-evidence.json` records source
and PDF paths/hashes, labels, glyph/strike RGB and independent underline RGB.
No DOCX or Word PDF is duplicated in this group.

Previously, split output built marker CSS once and copied it into both buffers.
Formatting history therefore retained shared black paint even when current and
previous declarations differed. For a shared paragraph with equal marker
identities, resolve marker CSS once with RejectChanges and once with
AcceptChanges and route each marker to the existing split buffer. Equal columns
still collapse as before; different marker colors can now activate the existing
two-column wrapper. Marker text and paragraph body content stay unchanged in
each view. No body formatting, shared CSS, PDF visitor or page-layout code changes.

Boundaries are conservative: color emission must be enabled, the paragraph must
belong to both revision views, and both markers must have equal text, numId,
level and separator. If paragraph-property history contains a different direct
numbering snapshot, retain the existing path even if the current marker context
shares an identity. Suppressed fields/paragraphs retain normal write routing.
The two in-memory guard tests are schema-valid and preserve existing paint for
changed numbering IDs/text; they do not claim Word correctness for those imports.

The sixteen Word-backed cases cover style/default changes, auto declarations,
unknown references, direct level/mark precedence, previous absent/explicit mark
colors and combined style/mark histories. All sources validate against Office
2013. Four HTML color option combinations and source immutability are checked.
The original matrix fails14 cases and passes the two direct-color controls.
Older shared-paint tests are updated to assert separate views; generic single-
color tests keep accept/reject/inline coverage, with split assertions here.

CLI checks cover twelve modes per source. Split rich HTML may change marker
paint and activate existing split wrappers. Removing markers and collapsing the
new wrappers must recover the original document, with both column bodies equal.
Plain split, accept/reject/inline HTML, Markdown and text must stay identical
(after LF normalization). Browser components isolate each view to compare
marker/strike RGB and independent red underline RGB with Word. They do not
claim whole-page layout or rejected body-format fidelity. Representative pairs
are retained in baseline/ and html/.

Final targeted CLI matrix:192 pairs,14 split marker-paint changes and178 other
normalized outputs unchanged. Reused controls add894 unchanged split exports;
the local-only sequence/hash remains stable. Browser components verify32 views
against Word, correcting19 visible baseline mismatches. The main focus suite
passes1424 tests with one existing skip, including both numbering guards.

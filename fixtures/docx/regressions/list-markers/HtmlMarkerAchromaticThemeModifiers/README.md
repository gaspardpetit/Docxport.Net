# Neutral theme modifiers on list markers

Word truncates the shared RGB channel when applying an intermediate tint or shade
to a neutral theme color. HTML previously omitted that marker color. Resolve
explicit sRGB theme entries with equal red, green and blue channels using integer
arithmetic, after the existing one-step theme mapping. Tint takes priority except
for inactive FF tint. Keep endpoint behavior and ignore marker RGB caches.

The same marker presentation resolver handles glyphs and independent underlines.
Glyph strikes follow the foreground; an independent underline keeps its own
color. Shared body/DOC/PDF color calculations and local PDF/layout work are
unchanged. Colored and near-neutral intermediate values remain on their previous
path: their HSL quantization requires separate work. System-color intermediates
also retain their previous path because Word's current palette can differ from
the saved lastClr cache.

58 generic DOCX sources have Word-exported PDFs under the matching truth folder.
48 supported cases cover black, white, gray, near-black/white, modifier boundaries,
both attributes, one-step mappings including chains/cycles, conflicting/near RGB
caches and style/document-default inheritance. Ten guards cover colored,
near-neutral and system-color intermediates. Word opened sources read-only,
exported PDFs and closed without saving repairs. Source/PDF hashes, visible
labels and glyph/strike/underline RGB are recorded in word-evidence.json;
rendered captures were inspected.

Tests validate Office 2013 packages, rich/plain color options independently of
font emission, and source XML immutability. CLI checks compare all four revision
modes, plain HTML, Markdown and text with main. Rich changes are confined to
marker foreground or underline color and its required independent strike span.
Browser component PDFs verify glyph/strike/underline RGB on gray; whole-page
layout is outside that comparison. Earlier rich HTML controls and the local-only
plain-Markdown sequence are checked separately.

The general HSL rule is documented in Microsoft's [Word implementation notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/8229a077-7fc8-4fba-96cc-c77b6a4fc768).
The neutral-channel truncation and system-color boundary here follow the retained
Word captures.

Final comparisons: 696 target pairs, 176 rich color changes (including required
independent strike spans) and 520 unchanged. All 1,780 prior rich HTML controls
and the local-only plain-Markdown sequence/hash are unchanged. Final binaries
reproduce all 2,476 target/control outputs. Browser PDFs match Word in 48 supported
cases, fixing 38 visible mismatches; ten guards preserve prior paint. Six malformed
modifier tests retain the unsupported path, independently of valid Word fixtures.

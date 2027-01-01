# Implicit paragraph Normal after ordinary cycle repair

When no paragraph (or untyped) style is named Normal, Word supplies implicit
paragraph defaults after an ordinary repaired cycle has no retained color.
An unrelated flagged default and a character style named Normal do not provide
paragraph Normal declarations. Previously HTML could emit black or borrow a
conflicting reserved-ID style's blue instead of the document-default brown.

The 21 generic synthetic DOCX files and Word 16.0 PDF captures cover custom and
missing default names, character Normal names, selected and outside cycle entries,
reversed definitions, RGB primaries, white, black, automatic and absent defaults.
A direct numbering-level green control retains priority. The reserved-black/auto
control preserves its existing explicit black CSS.

The fallback retains the ordinary-cycle boundary. Padded paragraph names/IDs,
ambiguous reserved IDs, unknown default flags and unsupported document themes
keep their previous paths. Nonparagraph padded names and uncaptured character-name
collision/order combinations remain guarded. Normal/default cycle members and
self cycles are outside this change. The document XML is never rewritten.

`word-evidence.json` binds source, Word PDF and CLI output hashes. Color comparisons
cover glyph, strikethrough and independent red underline; they do not establish
font or whole-page layout fidelity. Earlier source/PDF fixtures remain in place;
only Word-confirmed current expectations are promoted. Historical evidence must
not be added to the current totals.

Final checks: all 32 fresh/retained isolated and complete-HTML marker paints match
Word, correcting 27 visible mismatches. 384 target CLI pairs contain 108 changes
limited to outer marker foreground; 276 outputs are unchanged. All 2,245 earlier
accepted HTML controls and the local-only plain-Markdown sequence/hash are unchanged.
2,927 focused marker tests and 15,829 non-local tests pass, with one existing
skip. .NET Standard 2.0 builds with 46 existing warnings and zero errors.
Baseline and submission base: main 718cee82. Eight new in-memory identity/theme
guards retain previous fallback behavior; all 21 fresh fixtures pass Office 2013
schema validation. The five already-correct paint controls retain their output.

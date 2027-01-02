# Normal fallback after a colorless cyclic prefix

When an ordinary non-entry-first style cycle has no color declaration in its
readable backward-defined prefix, Word can use Normal's fallback color. Share the
existing Normal fallback rules after that prefix, including inherited colors,
document-default tails and missing/empty Normal-ID repair. A declaration before
the stopping point still wins, including auto or an unsupported theme color.

The new fallback requires one paragraph/untyped style named Normal, no conflicting
reserved Normal ID, and recognized paragraph-default flags. Identity collisions
and unknown flags keep their prior path. This matters for the auto-color conflict
guard: its existing black paint matches Word and must not become the conflicting
ID's blue. Existing entry-first, own/direct, cycle-member identity and selected-
in-cycle handling remain. Source styles, links and IDs are never rewritten.

49 fresh generic DOCX/Word PDF pairs cover Normal's own/inherited colors, cyclic
ancestry/document defaults, absent flags, ordinary custom defaults, missing/empty
IDs, implicit cycles, dangling tails, RGB/auto/themes, compatibility choices and
style-mark priority. Tests assert that the cycle is colorless, its exact definition
order, Normal identity shape, four font/color configurations and source XML
immutability. 47 sources validate directly for Office 2013; two retain only the
existing narrow styles.xml rPr-under-style-pPr schema exception accepted by Word.
Six additional in-memory guards cover unknown flags and character Normal names.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels and glyph/strike/independent-red-underline RGB are
verified, and rendered captures were inspected. Seven earlier guards now match
their retained Word captures. Their source/PDF bytes and fixture locations are
unchanged; promotedCases records new checks without copying inputs. Earlier
export/browser evidence and guard totals for those cases are historical.

Browser components match Word in 51 supported cases, correcting 42 paint
mismatches. Five identity guards retain previous paint. Components use Arial 12pt
on gray and compare glyph/strike/underline RGB; whole-page geometry is outside
that check. CLI comparisons cover four rich and four plain HTML revision modes,
Markdown/plain Markdown and text, allowing only the exact outer marker foreground
declaration to change. Four before/after HTML files are retained. Body/DOC/PDF
rendering and local PDF/layout work are unchanged. Only generic inputs are
submitted; other import/repair paths are not claimed correct here.

Final checks: 672 target CLI pairs, 176 exact foreground changes and 496 unchanged.
All 1,943 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,291 passed, one existing skip
(5 m 26 s). .NET Standard 2.0: 46 existing warnings and no errors.

Absent Normal cases promoted in HtmlMarkerAbsentNormalCycleDefaults
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Usable named Normal conflict fallback promoted in HtmlMarkerReorderedCycleNormalConflict
now matches its retained Word capture after ordinary cycle repair. Source/PDF bytes
are unchanged; previous CLI/browser paint and guard totals are historical for that
case. Other identity and special-cycle paths retain their documented boundaries.

The later usable duplicate Normal own-RGB case promoted in
HtmlMarkerUsableDuplicateNormalOwnColor now matches its retained Word capture.
Source/PDF bytes are unchanged; earlier CLI/browser paint and guard totals are
historical for that case. Other identity and definition-order paths remain guarded.

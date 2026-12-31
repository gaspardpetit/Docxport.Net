# Marker color from backward-defined cyclic ancestors

An ordinary paragraph style outside a basedOn cycle can inherit marker color
from cyclic ancestors declared earlier in styles.xml. In the captured
non-entry-first cases, follow links only while definition positions decrease,
reading the nearest declaration and stopping before a forward-defined link.
HTML previously stopped at every non-entry-first cycle and lost these colors.

Keep the existing entry-first fallback, own/pre-cycle/direct priorities and
literal typed lookup. The new path requires ordinary, unambiguous cycle IDs;
Normal/default members, duplicate/case-colliding IDs and IDs needing whitespace
repair retain their previous handling. A selected style inside the cycle and an
uncolored repaired prefix also keep their prior paths. No source IDs, links or
styles are rewritten. This affects HTML marker foreground and inherited strike
color; body/DOC/PDF rendering and local PDF/layout work are unchanged.

52 generic DOCX sources have matching Word PDFs under the corresponding truth
folder. Cases cover two- to five-member cycles, definition permutations, nearest
and deeper colors, stopping points, unrelated styles, selected-style position,
untyped/case-sensitive IDs, RGB/auto/theme colors and own/direct overrides.
Tests validate Office 2013 schema, exact cycle definition order, four font/color
configurations and source XML immutability. Three in-memory character-ID
collisions preserve the previous path, separately from Word-supported cases.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels and glyph/strike/independent-red-underline RGB are
verified; rendered Word and browser captures were inspected. All 52 sources are
schema-valid. Fifteen retained guards document other repair or color paths,
including an entry-first three-style cycle whose current paint differs from Word.
Their earlier behavior is preserved, not claimed correct.

17 earlier guards across 16 groups now match retained Word captures. Their
source/PDF bytes and fixture locations are unchanged; promotedCases records new
checks without copying inputs. Earlier export/browser evidence and guard totals
in those groups are historical for these cases.

Browser component PDFs match Word in 54 supported cases, correcting 46 paint
mismatches; fifteen guards retain prior paint. Components use Arial 12pt on gray
and check glyph/strike/underline RGB, not whole-page geometry. CLI comparisons
cover four rich and four plain HTML revision modes, Markdown/plain Markdown and
text. Changes are confined to the exact outer marker foreground declaration.
Existing rich HTML controls and the local-only sequence/hash are checked
separately. Four representative before/after HTML files are retained. All
submitted inputs are generic synthetic documents.

Microsoft's [basedOn implementation notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/2c24fcd8-38fb-467d-b9d1-fd2654e5fea6)
distinguish the standard's allowance for loops from Word's requirement for an
acyclic chain. The presentation policy here follows captured Word import results;
it is not a general cycle-repair or OOXML compliance claim.

Final checks: 828 target CLI pairs, 188 exact outer foreground changes and 640
unchanged. All 1,881 earlier rich HTML controls and the local-only plain-Markdown
sequence/hash are unchanged. Full non-local suite: 15,211 passed, one existing
skip (5 m 40 s). .NET Standard 2.0 builds with 46 existing warnings and no errors.

Colorless ordinary cycle cases promoted in HtmlMarkerColorlessCycleFallback
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

Ordinary-cycle cases promoted in HtmlMarkerOrdinaryCycleImportColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

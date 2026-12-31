# Ordinary cyclic marker ancestry follows Word's import cut point

For an ordinary unambiguous basedOn cycle, Word removes the forward link whose source is declared last in styles.xml. Other links survive. Read marker colors along that repaired path, stopping before crossing the removed edge. This replaces the earlier blanket entry-first fallback and backward-only approximation, and also supports a selected style inside an ordinary cycle. Own/direct and pre-cycle declarations retain their priority.

Before production edits, 25 color-position probes and 108 permutation/selection probes were opened read-only in Word. All 108 imported BaseStyle graphs confirm the same cut point, alongside PDF marker paint. The permanent fixtures independently capture and record Word's actual imported parent names and cut source. No source graph, style name or ID is rewritten; only HTML marker foreground/inherited strike paint changes.

67 fresh generic DOCX/Word PDF pairs cover two- through six-member cycles, entry-first/reversed/mixed definition orders, outside/inside selection, nearest/deeper/removed colors, no-color fallback, RGB/auto/themes, own/pre-cycle/direct overrides, untyped styles, case-sensitive IDs, aliases and unrelated definitions. All sources validate for Office 2013. Two initially invalid direct-override fixtures were corrected and recaptured before acceptance. Three in-memory character-ID collision cases retain their previous import path. Tests assert graph shape and definition order, forward cut identity, four font/color configurations and XML immutability.

Normal/default members, duplicate/case-colliding IDs, whitespace ID repair and padded Normal identities keep their prior paths. Their import behavior is not generalized here. An ordinary repaired chain without color shares the established guarded Normal fallback. Single-style self cycles retain prior handling. Word opened fixture sources read-only, exported PDFs and closed without saving repairs. Source/PDF hashes, native parent links, list labels and glyph/strike/independent-red-underline RGB are checked. Word/browser sample sheets were visually inspected.

Four earlier source cases across two owner groups now match their retained Word captures: the entry-first three-style permutation, selected-in-cycle, and two selected-style cycle controls. Source/PDF bytes and fixture locations are unchanged. Expectations that reuse those sources are updated by exact source path/hash in their existing groups, including currentExpectedCssColor overrides. Earlier CLI/browser output and guard totals are historical for those cases. Other identity guards remain unchanged.

All 71 supported Word/browser cases match Word, correcting 52 visible paint mismatches. Browser components compare Arial 12pt marker paint on gray, not whole-page geometry. Four before/after HTML samples are retained. CLI comparisons permit only exact outer marker foreground changes in rich HTML; four plain revision modes, Markdown/plain Markdown and text remain unchanged. Only generic fixtures are submitted. Body/DOC/PDF rendering and the original dirty local PDF/layout worktree are untouched. This is a Word-backed ordinary-cycle repair, not universal OOXML/import-repair conformance.

Final checks: 852 target CLI pairs, 208 foreground-only changes, 644 unchanged.
All 2,165 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,710 passed, one existing skip
(5 m 47 s). Focused marker suite: 2,865 passed. .NET Standard 2.0: 46 existing
warnings, zero errors. Baseline/full suite: main 6e7330f9; rebased onto main d376b6b8.

Post-rebase marker/locked-PAGE checks: 2,922 passed. All 71 accepted fixture
CLI exports and the local-only plain-Markdown hash match the pre-rebase outputs
with the submission core. All 2,236 compared marker inputs are field-free.

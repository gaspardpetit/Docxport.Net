# HTML marker color and cycle coverage checkpoint

The original bounded HTML list-marker color/cycle pass through
[PR #383](https://github.com/gaspardpetit/Docxport.Net/pull/383) closed with
[PR #384](https://github.com/gaspardpetit/Docxport.Net/pull/384). The [automatic/absent Normal-conflict follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerNormalConflictAutomaticColor/README.md)
added 20 generic cases and corrected ten retained examples. A subsequent
[implicit paragraph Normal follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerImplicitNormalCycleFallback/README.md)
added 21 generic cases and corrected eleven retained examples after ordinary cycle
repair. A [missing-ID Normal conflict follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerMissingIdNormalConflict/README.md)
added 17 generic cases and corrected three retained examples. The
[reordered-cycle conflict follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerReorderedCycleNormalConflict/README.md)
added 13 generic cases and corrected one retained example. The
[padded own-ID follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerPaddedNamedNormalOwnColor/README.md)
added nine generic cases and corrected one retained example. The
[space-only ID follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerSpaceOnlyNormalId/README.md)
added ten generic cases and corrected one retained example. The
[later usable duplicate-Normal follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerUsableDuplicateNormalOwnColor/README.md)
added ten generic cases and corrected six retained examples. The
[later missing-ID Normal follow-up](../fixtures/docx/regressions/list-markers/HtmlMarkerLaterMissingNormalFallback/README.md)
adds twelve generic cases and corrects one retained example. The [original closing inventory](https://github.com/gaspardpetit/Docxport.Net/blob/0a1ee23b5423c6c771cd2cac5a656439296f9087/docs/list-marker-color-cycle-inventory.json),
the [first follow-up inventory](https://github.com/gaspardpetit/Docxport.Net/blob/718cee82d7f767a194fdd7199d3f838d0300cd44/docs/list-marker-color-cycle-inventory.json),
the [implicit-Normal inventory](https://github.com/gaspardpetit/Docxport.Net/blob/5791232e6ab1cd500d529e81be51eaf2023bef7f/docs/list-marker-color-cycle-inventory.json),
the [missing-ID inventory](https://github.com/gaspardpetit/Docxport.Net/blob/3ae3695f65549ad5e96b7c520b21b907853d0770/docs/list-marker-color-cycle-inventory.json),
the [reordered-cycle inventory](https://github.com/gaspardpetit/Docxport.Net/blob/13fbef3871828626e5f8a836da1b969ef3659f1e/docs/list-marker-color-cycle-inventory.json),
the [padded own-ID inventory](https://github.com/gaspardpetit/Docxport.Net/blob/945f4673eab3efc899821ad40c11f96a2ab673aa/docs/list-marker-color-cycle-inventory.json),
the [space-only ID inventory](https://github.com/gaspardpetit/Docxport.Net/blob/62605baa200f8ee70f0869d6ad05e0d38e257788/docs/list-marker-color-cycle-inventory.json),
and [later usable Normal inventory](https://github.com/gaspardpetit/Docxport.Net/blob/dfcc6630ca958d57cbe6d8a45973012ef53e7648/docs/list-marker-color-cycle-inventory.json)
remain in history; the linked inventory below describes the current corpus. Word-visible output
is the presentation oracle where it differs from a literal OOXML traversal.
This is coverage of retained synthetic cases, not universal Word/OOXML conformance.
The [fixture index](../fixtures/docx/regressions/list-markers/README.md) also covers
counter, start/restart and localized formatter work; those areas are not re-audited
by this color/paint inventory. The current report identifies its comparison base
and LF-normalized resolver-source hash; the base commit is not a claim that the
follow-up implementation already existed at that commit.

## Supported boundaries

| Area | Tested behavior | Boundary |
| --- | --- | --- |
| Color precedence | Direct numbering/paragraph-marker declarations, selected-style own color and pre-cycle declarations retain their tested priorities. | A paint comparison does not establish font, geometry or whole-page fidelity. |
| Normal fallback | Captured named/inherited Normal cases, document-default tails, selected missing/empty-ID repairs and an unambiguous ASCII-space-padded paragraph Normal. | Conflicting names/IDs, other whitespace and other import repairs remain guarded. |
| No named Normal | Document defaults can supply an implicit paragraph Normal. A lone character, table or numbering style with reserved ID Normal does not supply paragraph declarations. | Duplicate IDs, named-Normal conflicts and invalid lexical values are not generalized. |
| Ordinary cycles | Word removes the forward basedOn link whose source is declared last. Other links can supply color to outside or selected-in-cycle styles. Retained cases cover two through six members, permutations, mixed orders and nearest/deeper/removed declarations. | Normal/default members, ambiguous IDs, padded identities and self cycles retain their separate paths. Source graphs are never rewritten. |
| Themes and decoration paint | Retained RGB, automatic/base theme, endpoint, neutral and saturated primary modifier cases; independent glyph/strike/underline color. | Mixed-hue precision, system palette policy and combinations outside these cases remain deferred. |
| Revision/export modes | The implementation PR compared four rich and four plain HTML revision modes, Markdown/plain Markdown and text. | This closing inventory freshly exports accepted rich HTML only. It does not establish all revision/history semantics. |

The first follow-up keeps automatic/absent selection distinct from unsupported themes.
Only an unambiguous named Normal with a nonempty, unpadded unique ID can replace
incorrect conflicting-ID paint; already-correct black declarations are retained.
Duplicate/case-colliding selected Normal IDs, padded/duplicate names and unknown default flags keep
their prior behavior. Historical guard flags for the ten corrected sources are
cleared only after comparing their retained Word captures.

The implicit-Normal follow-up uses document defaults when no paragraph/untyped
style is named Normal and an ordinary repaired cycle has no retained color.
Unrelated flagged defaults and captured character Normal names do not supply
paragraph fallback paint. It preserves padded/ambiguous identities, unsupported
theme declarations, unmeasured name-collision/order combinations and already-correct
black CSS. Its 32 fresh/retained comparisons match Word for glyph, strike and
underline RGB in isolated markers and complete exported HTML, correcting 27
visible differences. Only the eleven Word-confirmed owner guard flags are cleared.

The missing-ID conflict follow-up repairs one unambiguous named paragraph Normal
before ancestry traversal. Exact Normal references close back to that repaired
style; usable ancestors retain priority, while cyclic/exhausted ancestry uses
document defaults. Three retained differences and twelve new ones are corrected.
Its 18 supported cases match Word in isolated and complete-HTML paint checks;
two new padded-ID/duplicate-name guards retain measured paint differences.
Seven in-memory identity/theme guards retain previous behavior. Existing source
and Word PDF bytes are unchanged for the three promoted cases.

The reordered-cycle conflict follow-up shares the tested usable named-Normal
fallback after ordinary reordered/selected-in-cycle repair. It requires an
unambiguous named ID/name and one exact flagged paragraph reserved-ID default;
already-correct black/automatic CSS, unsupported themes and special cycles retain
previous paths. Eleven supported fresh/retained isolated and complete-HTML paint
comparisons match Word, correcting seven differences. Three new captured import/
theme guards retain measured paint differences, and seven in-memory guards retain
previous fallback behavior. The promoted source/Word PDF bytes are unchanged.

The padded own-ID follow-up retains a named Normal's own RGB with otherwise
unique ASCII-space-padded IDs after ordinary reordered/selected cycle repair.
It uses trimming only to detect collisions; it does not rewrite the graph or
extend inherited-only/theme declarations. Ten fresh/retained isolated and complete-
HTML paint comparisons match Word, correcting five visible differences. Twelve
in-memory guards retain prior import/declaration boundaries. Black/automatic and
already-correct entry-first/direct-level output remain unchanged. No new captured
guard examples are added; one previously deferred source now matches Word.

The space-only ID follow-up permits named Normal fallback in the existing reserved-
ID conflict path when that is the document's only blank identity and it consists
of ASCII spaces. Its actual ancestry references remain intact: a direct reserved-
ID reference stays blue, a nearer ancestor stays purple and a closed cycle uses
document defaults. This keeps the existing missing-ID rebinding rule separate.
Eleven fresh/retained isolated and complete-HTML paint comparisons match Word,
correcting seven visible differences. Nine in-memory guards preserve other
whitespace, competing blank identities, ambiguous names/IDs and unsupported
flags/themes. One retained difference is resolved without new captured guards.

The later usable duplicate-Normal follow-up retains an own RGB declared on the
later usable paragraph/untyped Normal when the earlier Normal is the sole flagged,
colorless paragraph default with missing/empty ID. It requires no reserved-ID
collision or other blank identity and does not extend inherited/theme declarations.
Surviving cycle declarations retain priority. Fifteen supported fresh/retained
isolated and complete-HTML paint comparisons match Word, correcting eleven visible
differences. The reversed Normal-definition case retains its measured purple-versus-
black difference. Twelve in-memory guards preserve other import/declaration paths.
Six retained source/Word PDF pairs remain byte-identical.

The later missing-ID Normal follow-up covers the reverse of that qualified pair.
It applies the validated missing-ID ancestry policy when the sole colorless
paragraph default comes later. Exact references to Normal or the earlier usable
ID close this repaired fallback, as confirmed with both direct and nearer-colored
ancestor captures. Known unique unpadded ancestry is required; dangling, colliding,
padded and theme-based ancestry retain prior paths. Thirteen supported fresh/
retained isolated and complete-HTML paint comparisons match Word, correcting nine
visible differences. Sixteen memory guards preserve other declaration/import
boundaries. One older guard is resolved and no new captured guards are added.

The ordinary-cycle group records native Word `BaseStyle` parent names and the
removed edge for all 67 new sources. Its 71 new/retained browser comparisons match
Word and correct 52 visible paint mismatches. Earlier source/PDF fixtures were
retained in their original groups; source-hash-bound reused expectations were
updated there. Earlier evidence marked historical must not be summed with newer
case counts or treated as an independent current verification.

## Inventory and remaining work

The [machine-readable inventory](list-marker-color-cycle-inventory.json) is the
authoritative count and per-case list for this checkpoint. It binds source and
Word PDF hashes, owner evidence, the accepted HTML corpus, and current paint
comparisons for explicit historical guards. The six existing inline tests now
have [explicit evidence records](../fixtures/docx/regressions/list-markers/HtmlMarkerGlyphStyleColor/inline-word-evidence.json).
Those existing DOCX/PDF bytes are unchanged; the follow-up groups add their own new captures.

The current audit resolves all 2,348 source owners and verifies their retained Word
PDF hashes and accepted HTML hashes. Its 48 explicitly flagged examples classify as:

| Family | Paint matches Word | Confirmed paint difference | Unmeasured |
| --- | ---: | ---: | ---: |
| Style/import identity | 3 | 11 | 0 |
| Theme/color policy | 12 | 21 | 0 |
| Revision history | 1 | 0 | 0 |
| **Total guarded examples** | **16** | **32** | **0** |

The 32 differences are retained examples across two families, not 32 independent
fixes or an exhaustive bug count. One previous difference is corrected; this
follow-up adds no new captured guard examples. For example, an ambiguous Normal identity remains deferred; a mixed-hue tint
retains Word's `A6BFDD` versus HTML black. The inventory links every case to its exact source,
Word capture and current measured colors. Unflagged examples are freshly checked
against accepted export hashes here, not newly compared with Word paint.

A guard is a retained boundary, not automatically a defect. `accepted-boundary`
means this retained capture's isolated glyph/strike/underline RGB matches Word;
it does not remove that boundary or establish every related import pattern.
`confirmed-paint-mismatch` records a measured difference and remains explicitly
deferred. `unmeasured` means the comparison could not isolate the marker reliably;
it is not a passing result. Counts apply to unique retained sources, not every
in-memory guard test, all fixtures in the repository, or every possible input.

The remaining families are deliberately outside this checkpoint:

- Conflicting Normal names/IDs, ambiguous or missing-ID imports, special
  Normal/default cycle members, and repairs outside the documented predicates.
- General mixed-hue theme quantization, system palette/automatic-color policy,
  and unsupported modifier combinations.
- Broader revision histories and split-view combinations.
- Font/script/fallback selection, shaping and bidi/native advances, decoration
  widths/pattern geometry, picture markers, and body/DOC/PDF integration.
- Comprehensive numbering/reference/story/compatibility conformance. This
  accepted-HTML paint corpus supplies no such guarantee.

The checkpoint can close with these limitations recorded. A later change should
start from a named remaining case, obtain Word evidence and preserve the accepted
corpus; discovering another malformed-import variant does not reopen an unbounded
compliance goal automatically.

## Validation and reproduction

The implementation PR recorded 15,710 non-local tests passing with one existing
skip on its stated pre-rebase base, then 2,922 marker/locked-PAGE checks passing
after rebase. Its 852 target CLI pairs allowed 208 outer marker foreground changes
and left 644 unchanged; 2,165 other accepted HTML controls and the local-only
sequence/hash were unchanged. These are recorded implementation measurements,
not a fresh full-suite claim for this documentation PR.

The current inventory validates the corpus in the exact
[population manifest](../fixtures/docx/regressions/list-markers/HtmlMarkerNormalConflictAutomaticColor/word-evidence.json).
Use revision `0a1ee23b` and its audit tool to reproduce the original closing report;
its 2,236-source corpus and 60 deferred examples are historical, not overwritten
or silently asserted to match the new implementation.
Guard comparisons render isolated marker components in Arial 12pt and compare
RGB sets with retained Word PDFs. They do not compare line endpoints, widths,
patterns, font identity, body layout or entire pages. Captures are not regenerated.

The retained hashes were captured on Windows with the checkpoint font environment.
A different rendering environment can change export bytes; investigate such a
difference before treating it as a regression or replacing evidence.

To reproduce the current follow-up from this revision with Python and .NET installed:

```sh
python -m pip install -r tools/list-markers/requirements-coverage.txt
python -m playwright install chromium
dotnet build DocxportNet.Cli/DocxportNet.Cli.csproj
python tools/list-markers/audit-color-cycle-coverage.py --cli DocxportNet.Cli/bin/Debug/net8.0/docxport.dll --check
```

On a machine with Edge, `--browser-channel msedge` can use it instead of installing
Chromium. Exports and intermediate PDFs stay under `output/marker-color-cycle-coverage`.
`--reuse-exports` skips conversion for an existing checkpoint export, but still
checks its hash before use. Changed hashes or measurements require investigation;
do not update the report or Word captures merely to make validation pass.

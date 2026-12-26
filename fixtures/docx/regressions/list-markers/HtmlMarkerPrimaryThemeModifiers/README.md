# Theme modifiers for primary and secondary marker hues

Fully saturated red, green, blue, cyan, magenta and yellow can use exact integer
arithmetic without a general HSL round trip. Their RGB channels have two extrema,
with minimum 0 or maximum 255. Modify doubled luminance, clamp the two extrema
and truncate the resulting channels as Word does. This includes dark/light
variants and preserves hue across the luminance midpoint.

This extends only HTML marker glyph/underline presentation. Neutral arithmetic,
endpoints, one-step mappings, tint priority, RGB-cache handling, source-kind and
malformed-value guards remain. Mixed hues (including near-primary/near-neutral
colors) and system-color intermediates keep their previous path. Shared
body/DOC/PDF color calculations and local PDF/layout work are unchanged.

60 fresh generic DOCX/Word PDF pairs plus 14 reused pairs cover the six hues,
dark/light and near-black/white variants, modifier boundaries, simultaneous
attributes, mappings/chains/cycles, conflicting/near RGB caches, style/default
inheritance and guarded colors. The four mapping sources distinguish mixed
accent1 RGB from the primary accent2 target; all baseline/current export hashes
were rechecked after strengthening these fixtures. All 74 inputs pass Office
2013 schema validation, four font/color configurations and XML immutability
checks. Ten reused and four fresh guards retain prior paint.

38 earlier guards across 26 groups now match their retained Word captures.
Their source/PDF bytes are unchanged. They keep their original tests and fixture
locations; promotedCases records their new checks without copying inputs. Earlier
CLI/browser output and guard totals in those groups are historical for these
cases. Source/PDF hashes, labels and glyph/strike/underline RGB are verified for
all affected cases. Word opened fresh sources read-only, exported PDFs and closed
without saving repairs; rendered captures were inspected.

CLI comparisons cover four rich and four plain HTML revision modes, Markdown,
plain Markdown and text. Changes are confined to outer marker foreground or
underline color and its required independent strike span. Existing rich HTML
controls and the local-only plain-Markdown sequence are checked separately.
Browser component PDFs compare glyph/strike/underline RGB on gray, with 98 Word
matches, 94 corrected paint mismatches and 14 unchanged guards. Whole-page layout
is outside that comparison. Four representative before/after HTML files are
retained. Only generic synthetic inputs are submitted.

Microsoft's [Word implementation notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/8229a077-7fc8-4fba-96cc-c77b6a4fc768)
describe the HSL luminance transform. The exact-arithmetic subset here is checked
against Word; general mixed-hue quantization remains separate work.

Final checks: 1,344 target pairs, 376 rich color/required strike-separation changes
and 968 unchanged; all 1,786 earlier rich HTML controls and the local-only sequence/
hash are unchanged. Full non-local suite: 15,154 passed, one existing skip. The
final 74-case fixture suite also passed after mapping-source preconditions were
strengthened; production code and all 48 mapping-pair output hashes are unchanged.

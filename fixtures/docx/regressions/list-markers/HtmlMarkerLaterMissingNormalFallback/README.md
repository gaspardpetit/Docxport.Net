# Later missing-ID Normal ancestry fallback

With the two qualified Normal identities from the preceding own-RGB rule, Word
uses the later definition. When the flagged colorless missing/empty-ID paragraph
default comes later, its validated ancestry supplies marker color. HTML previously
kept this order guarded and emitted black.

Word's import behavior matters for references: both exact Normal and the earlier
usable Normal ID close this repaired fallback. Word discards nearer ancestry color
when such a cycle closes, then uses document defaults. Direct and nearer-ancestor
references to the earlier usable ID are captured separately. Source IDs and graph
links remain unchanged; only the color traversal applies this repair.

Twelve generic DOCX/Word 16.0 PDF pairs cover usable and exhausted ancestry,
closed/implicit/duplicate-ID references, empty IDs, explicit default own blue,
black fallback, declaration order and retained cycle priority. All twelve sources
pass Office 2013 schema validation. Four color configurations and XML immutability
are checked. Sixteen in-memory guards preserve incomplete/padded/colliding ancestry,
themes, competing defaults, other blank identities and the preceding own-RGB rule.
The competing-default guard is bound to its actual earlier-green baseline output.

The rule retains the existing tight pair-of-identities predicate. New ancestry
traversal requires known unique unpadded references, with the two captured cycle
anchors handled explicitly. It does not extend dangling or theme-based ancestry.
Existing own declarations, direct numbering and surviving cycle colors retain
priority; already-correct black output stays byte for byte unchanged.

`word-evidence.json` binds source/PDF and export hashes. Glyph, strike and independent
red underline RGB are compared in isolated and complete HTML. This evidence does
not establish fonts, geometry or whole-page fidelity. The promoted source/PDF pair
stays in its original group with unchanged bytes; older paint/guard totals for
that case are historical.

Final checks: all 13 supported fresh/retained isolated and complete-HTML marker
paints match Word, correcting nine visible differences. 156 target CLI pairs
contain 36 changes limited to outer marker foreground; 120 outputs are unchanged.
All 2,335 earlier accepted HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. 3,059 focused marker tests and 16,411 non-local tests
pass, with one existing skip (5 m 13 s). .NET Standard 2.0 builds with 46 existing
warnings and zero errors. Baseline and submission base: main dfcc6630. Baseline
reuse is source/HTML-hash-bound with twelve fresh baseline CLI probes; only PDF
highlight production files changed since those cached exports. All candidate
exports were regenerated.

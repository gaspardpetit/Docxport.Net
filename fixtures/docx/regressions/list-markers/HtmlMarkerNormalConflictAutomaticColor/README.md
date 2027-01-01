# Automatic/absent named-Normal color over a conflicting reserved ID

This focused follow-up addresses one deferred import-identity selection case. When a flagged paragraph style uses ID Normal under another explicit name, an unambiguous different paragraph style named Normal still supplies automatic or absent marker color in Word. Do not fall back to the conflicting ID style's colored declaration merely because named Normal has no explicit usable RGB. Select its auto/absent result through the existing marker-color policy; no global automatic-color/background policy is introduced.

The new path requires a nonempty unpadded unique named-Normal ID, exactly one reserved ID, one case-insensitive trimmed Normal name and recognized paragraph-default flags. Unsupported themes and ambiguous/missing/padded identities keep their prior paths. Existing usable named colors retain priority. If the conflicting ID already resolves to black, retain that exact declaration and output. No styles, IDs, links or source declarations are rewritten.

20 fresh generic DOCX/Word PDF pairs cover own/inherited auto, absent/default auto, cyclic Normal ancestry, case-varied names, untyped identity, default flags, alternative IDs and red/white/purple conflicting colors. All validate for Office 2013. Twelve in-memory identity/declaration guards retain previous behavior; an additional already-black control preserves its paint. Tests check Normal name/ID separation, four font/color configurations and XML immutability.

Word opened sources read-only, exported PDFs and closed without saving repairs. Source/PDF hashes, labels and glyph/strike/independent-red-underline RGB are verified. Ten earlier mismatched sources across four groups match their retained Word captures after correction; original DOCX/PDF bytes and locations are unchanged. Their old guard classifications and CLI/browser output are historical. The existing auto-existing-match black source remains byte-identical in HTML, rather than being normalized to an absent color declaration.

All 30 new/retained isolated browser comparisons match Word, correcting 29 visible paint mismatches; the new default-on case is an unchanged control. Complete HTML renders of the same 30 inputs also match Word's marker glyph/strike/underline RGB, including inherited CSS behavior. Geometry, body text, font identity and global auto-color policy are outside that measurement. Four before/after HTML samples are retained.

CLI comparisons allow only exact outer marker foreground changes in rich HTML. Four plain revision modes, Markdown/plain Markdown and text stay unchanged. All fixtures are generic synthetic inputs. Body/DOC/PDF rendering and the original dirty local PDF/layout checkout are untouched. This case does not generalize ambiguous Normal imports or claim universal OOXML parity.

Final checks: 360 target CLI pairs, 116 foreground-only changes, 244 unchanged.
All 2,226 earlier rich HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. Full non-local suite: 15,800 passed, one existing skip
(5 m 20 s). Focused marker suite: 2,898 passed. .NET Standard 2.0: 46 existing
warnings, zero errors. Baseline and submission base: main 0a1ee23b.

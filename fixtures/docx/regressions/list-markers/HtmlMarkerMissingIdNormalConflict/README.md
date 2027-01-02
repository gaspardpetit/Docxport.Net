# Missing named Normal ID with a conflicting reserved default

Word repairs an unambiguous paragraph style named Normal with an absent or empty
ID before it follows marker-color ancestry. An exact Normal reference returns to
that repaired style, even if a different flagged default has the reserved ID.
A usable ancestor supplies color; cyclic or exhausted ancestry uses document
defaults. Previously HTML borrowed blue from the unrelated reserved-ID default.

The 17 generic synthetic sources and Word 16.0 PDF captures cover missing/empty
IDs, RGB/automatic/absent document defaults, own and inherited declarations,
closed ancestry cycles and exact reserved-ID references. Reversed list definitions,
direct own green and already-correct black retain their output. Padded IDs and
duplicate names remain guarded: Word paints brown while retained HTML paints blue.
Those two explicit boundaries are measured differences, not passing comparisons.

The repair is limited to the existing flagged reserved-ID conflict path with one
trimmed Normal name, one reserved ID and recognized default flags. It does not
rewrite source XML or change other missing-ID import paths. Seven in-memory name,
ID, unknown-flag and unsupported-theme guards preserve previous behavior. The
prior empty-ID automatic-color guard is replaced by the Word-captured own-auto case.

`word-evidence.json` binds source/PDF hashes and export comparisons. Glyph,
strikethrough and independent red underline are measured in isolated and complete
HTML. These comparisons do not establish font, geometry or whole-page fidelity.
Retained source/PDF bytes remain in their original groups; historical evidence
marked as superseded must not be counted as current independent verification.

Final checks: 18 supported fresh/retained isolated and complete-HTML marker paints
match Word, correcting 15 visible mismatches. Two new guarded differences retain
prior HTML output. 240 target CLI pairs contain 60 changes limited to outer marker
foreground; 180 outputs are unchanged. All 2,274 earlier accepted HTML controls and
the local-only plain-Markdown sequence/hash are unchanged. 2,950 focused marker
tests and 16,016 non-local tests pass, with one existing skip (5 m 13 s).
.NET Standard 2.0 builds with 46 existing warnings and zero errors. Baseline and
submission base: main 5791232e. All 17 sources pass Office 2013 schema validation;
four font/color configurations and XML immutability are checked.

The space-only named Normal ID case promoted in HtmlMarkerSpaceOnlyNormalId now
matches its retained Word capture. Source/PDF bytes are unchanged; previous CLI/
browser paint and guard totals are historical for that case. Other whitespace
and ambiguous import paths retain their prior boundaries.

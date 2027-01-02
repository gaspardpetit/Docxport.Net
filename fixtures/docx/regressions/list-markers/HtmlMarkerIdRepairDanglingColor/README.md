# Ordinary dangling references during Normal ID repair

Word terminates ordinary missing basedOn references under an unambiguous Normal
with a missing/empty ID. Retain the nearest known ancestor color, then document
defaults when none is declared. Keep the exact implicit Normal reference special:
it closes the assigned-ID cycle and discards ancestry. Case and whitespace are
literal; lowercase normal and spaced references retain local color in Word.

The existing unique Normal name/no-Normal-ID-collision, typed/ordinal lookup,
cycle detection, own/direct priority and implicit-black handling remain. Ambiguous
identities, unsupported modifiers and reverse list order keep earlier paint.
No source IDs/references are rewritten; stable-ID behavior is unchanged.

54 fresh synthetic DOCX/Word PDF pairs plus twelve reused pairs cover missing/
empty IDs, ancestor/list-cycle depths, RGB/auto, nearest run/mark priority,
compatibility choices, themes/endpoints, flags/aliases, both ancestor orders,
ordinal IDs, document defaults and own/direct overrides. Reference probes include
Normal1, NormalAlias, Heading1, DefaultParagraphFont, Title, case and whitespace,
with black defaults to distinguish retained color from cycle repair. Direct
missing-parent cases test default fallback. 63 sources validate for Office2013
after compatibility processing; three style-mark cases allow only the existing
narrow styles.xml rPr-under-pPr/style schema exception. Four font/color
configurations, intended absent/empty ID shape and source immutability are tested.

Word opened sources read-only, exported PDFs and closed without saving repairs.
Source/PDF hashes, labels, glyph/strike RGB and independent red underline RGB
are recorded in word-evidence.json; rendered captures were inspected. 62 cases
match Word; four unsupported/import guards retain earlier paint. Nine previous
missing-reference guards are promoted with retained Word PDFs; earlier export/
browser evidence is historical. Three reused controls preserve implicit cycles
and the original implicit-reference black result.

CLI comparisons allow only the exact outer marker foreground declaration to
change; every other declaration and HTML byte (LF normalized) is retained.
Plain HTML, Markdown and text remain identical. Browser component PDFs compare
glyph/strike RGB and independent underlines on gray; whole-page layout is outside
that check. Only generic synthetic inputs are submitted.

Final CLI checks: 792 target pairs, 196 rich marker-color-only changes and
596 unchanged; marker HTML identical across four rich revision modes. All
1,714 earlier rich HTML controls and the local-only sequence/hash are unchanged.
Browser checks match Word in 62 supported cases, including 49 visible fixes;
four guarded cases retain prior paint.

Primary/secondary hue modifier cases promoted in HtmlMarkerPrimaryThemeModifiers
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
mixed-hue/system-color intermediates retain their prior scope.

Backward-defined ordinary cycle cases promoted in HtmlMarkerCycleDefinitionOrderColor
now match their retained Word captures. Source/PDF bytes are unchanged. Earlier
CLI/browser output and guard totals here are historical for those cases. Other
identity, definition-order and selected-in-cycle repair paths retain prior scope.

The later usable duplicate Normal own-RGB case promoted in
HtmlMarkerUsableDuplicateNormalOwnColor now matches its retained Word capture.
Source/PDF bytes are unchanged; earlier CLI/browser paint and guard totals are
historical for that case. Other identity and definition-order paths remain guarded.

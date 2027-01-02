# Named Normal fallback with an ASCII-space-only ID

Word can use a named paragraph Normal whose ID consists only of ASCII spaces in
the reserved-default conflict path. HTML previously borrowed the unrelated default's
blue because ancestry traversal rejected this ID. Permit the known fallback while
retaining valid references to the separately defined reserved ID Normal.

This differs from the existing missing-ID repair: exact Normal references can
close back on a truly missing identity, whereas the captured space-only style
continues to reference the separate reserved-ID style. A direct-reference control
stays blue; a nearer usable ancestor stays purple. Closed ancestry cycles use
document defaults. Source IDs and ancestry graphs are never rewritten.

Ten generic DOCX/Word 16.0 PDF pairs cover one/multiple spaces, usable ancestors,
closed cycles, reserved references, automatic/own color, already-correct black and
direct numbering priority. All ten sources pass Office 2013 schema validation;
four color configurations and XML immutability are checked. Nine in-memory guards
preserve tabs/NBSP, another missing identity, ambiguous names/IDs, unknown default
flags and unsupported themes. Other cycle/import paths retain their prior behavior.

`word-evidence.json` binds source/PDF and CLI hashes. Glyph, strike and independent
red underline are compared in isolated markers and complete HTML; this evidence
does not establish fonts, geometry or whole-page layout fidelity. The retained
source/PDF pair stays in its original group without byte changes. Earlier paint
and guard totals superseded by this follow-up are historical.

Final checks: all eleven fresh/retained isolated and complete-HTML marker paints
match Word, correcting seven visible differences. 132 target CLI pairs contain
28 changes limited to outer marker foreground; 104 outputs are unchanged. All
2,315 earlier accepted HTML controls and the local-only plain-Markdown sequence/
hash are unchanged. 3,009 focused marker tests and 16,183 non-local tests
passed before the main rebase, with one existing skip (8 m 59 s). .NET Standard 2.0 builds with 46 existing
warnings and zero errors. Comparison baseline: main 945f4673. Submission base: main 2df49642.

After the clean rebase onto native PDF underline integration, 3,147 marker/
shared-PDF tests pass with no skips (14 s). All 2,326 accepted HTML sources
were freshly exported with the rebased CLI and match their recorded hashes. All
132 target mode pairs and the local-only plain-Markdown sequence/hash were
rechecked; their results are unchanged. .NET Standard 2.0 again builds with 46
warnings and zero errors. The original dirty PDF/layout checkout was untouched.

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;

namespace DocxportNet;

/// <summary>Options for conservative DOCX cleanup. Future filters are opt-in additions.</summary>
public sealed class DxpDocxSimplificationOptions
{
    public bool MergeEquivalentRuns { get; set; } = true;
    public bool ConsolidateTextNodes { get; set; } = true;
    public bool RemoveProofErrors { get; set; }
    /// <summary>Remove direct and style-based noProof declarations; changes future proofing behavior.</summary>
    public bool RemoveNoProof { get; set; }

    /// <summary>Remove editing-session RSID metadata; preserves tracked revisions but loses comparison/merge provenance.</summary>
    public bool RemoveRsidInfo { get; set; }

    /// <summary>Remove complete, unambiguous _GoBack bookmark pairs; loses the saved editing-position target.</summary>
    public bool RemoveGoBackBookmark { get; set; }

    internal DxpDocxSimplificationOptions Snapshot() => new() {
        MergeEquivalentRuns = MergeEquivalentRuns,
        ConsolidateTextNodes = ConsolidateTextNodes,
        RemoveProofErrors = RemoveProofErrors,
        RemoveNoProof = RemoveNoProof,
        RemoveRsidInfo = RemoveRsidInfo,
        RemoveGoBackBookmark = RemoveGoBackBookmark
    };
}

/// <summary>Counts of actual changes, rather than estimates of rendering equivalence.</summary>
public sealed class DxpDocxSimplificationReport
{
    public int PartsChanged { get; internal set; }
    public int ParagraphsVisited { get; internal set; }
    public int RunsMerged { get; internal set; }
    public int TextNodesMerged { get; internal set; }
    public int ProofErrorsRemoved { get; internal set; }
    public int NoProofRemoved { get; internal set; }
    public int RsidAttributesRemoved { get; internal set; }
    public int RsidElementsRemoved { get; internal set; }
    /// <summary>Number of removed _GoBack bookmark pairs (one start and one end).</summary>
    public int GoBackBookmarksRemoved { get; internal set; }
    internal int Changes => GoBackBookmarksRemoved + RsidAttributesRemoved + RsidElementsRemoved + RunsMerged + TextNodesMerged + ProofErrorsRemoved + NoProofRemoved;
}

public sealed class DxpDocxSimplificationResult
{
    internal DxpDocxSimplificationResult(byte[] bytes, DxpDocxSimplificationReport report)
    {
        DocumentBytes = bytes;
        Report = report;
    }

    public byte[] DocumentBytes { get; }
    public DxpDocxSimplificationReport Report { get; }
}

/// <summary>Simplifies a cloned DOCX package without evaluating fields or rebuilding stories.</summary>
public static class DxpDocxSimplifier
{
    public static DxpDocxSimplificationResult Simplify(byte[] docxBytes, DxpDocxSimplificationOptions? options = null)
    {
        if (docxBytes == null) throw new ArgumentNullException(nameof(docxBytes));
        if (docxBytes.Length == 0) throw new ArgumentException("A non-empty DOCX byte array is required.", nameof(docxBytes));
        var engine = new DxpParagraphSimplifier((options ?? new()).Snapshot());
        using var stream = new MemoryStream();
        stream.Write(docxBytes, 0, docxBytes.Length);
        stream.Position = 0;
        using (var document = WordprocessingDocument.Open(stream, true, new OpenSettings { AutoSave = false }))
            engine.ProcessDocument(document);
        // Avoid rewriting even ZIP metadata when nothing changed.
        return new DxpDocxSimplificationResult(
            engine.Report.Changes == 0 ? (byte[])docxBytes.Clone() : stream.ToArray(), engine.Report);
    }

    public static DxpDocxSimplificationResult Simplify(string inputPath, string outputPath,
        DxpDocxSimplificationOptions? options = null)
    {
        if (string.IsNullOrWhiteSpace(inputPath)) throw new ArgumentException("Input path is required.", nameof(inputPath));
        if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("Output path is required.", nameof(outputPath));
        var comparison = Path.DirectorySeparatorChar == '\\' ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (string.Equals(Path.GetFullPath(inputPath), Path.GetFullPath(outputPath), comparison))
            throw new ArgumentException("Use a different output path to preserve the input.", nameof(outputPath));
        var result = Simplify(File.ReadAllBytes(inputPath), options);
        var directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (directory != null) Directory.CreateDirectory(directory);
        File.WriteAllBytes(outputPath, result.DocumentBytes);
        return result;
    }
}

// Independent implementation. No upstream transformation code is incorporated.
internal sealed class DxpParagraphSimplifier
{
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string XmlNamespace = "http://www.w3.org/XML/1998/namespace";
    private readonly DxpDocxSimplificationOptions _options;
    internal DxpDocxSimplificationReport Report { get; } = new();

    // Fail closed for spacing, shaping, fit-text, revision properties and extensions.
    private static readonly HashSet<string> OrdinaryRunProperties = new(StringComparer.Ordinal) {
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
        "u", "color", "sz", "szCs", "highlight", "lang", "noProof", "vanish", "webHidden"
    };

    internal DxpParagraphSimplifier(DxpDocxSimplificationOptions options) => _options = options;

    internal void ProcessDocument(WordprocessingDocument document)
    {
        var visited = new HashSet<Uri>();
        foreach (var part in EnumerateParts(document.Parts.Select(p => p.OpenXmlPart), visited))
        {
            // Only WordprocessingML XML; unrelated package parts remain unopened.
            if (part is not MainDocumentPart && part is not StylesWithEffectsPart &&
                (!part.ContentType.Contains("wordprocessingml.") || !part.ContentType.EndsWith("+xml", StringComparison.Ordinal)))
                continue;
            var root = part.RootElement;
            if (root == null || root.NamespaceUri != WordNamespace) continue;
            int before = Report.Changes;
            if (_options.RemoveGoBackBookmark) RemoveGoBackBookmarks(root);
            if (_options.RemoveRsidInfo)
            {
                RemoveRsidAttributes(root);
                // Remove whole settings lists first; count each removed subtree once.
                foreach (var list in root.Descendants().Where(e => e.NamespaceUri == WordNamespace &&
                    ((e.LocalName == "rsids" && root is Settings) || e.LocalName == "rsid")).ToArray())
                {
                    if (list.Ancestors().LastOrDefault() != root) continue;
                    list.Remove();
                    Report.RsidElementsRemoved++;
                }
            }
            foreach (var paragraph in root.Descendants<Paragraph>().ToArray()) ProcessParagraph(paragraph);
            if (_options.RemoveNoProof && root is Styles)
                foreach (var noProof in root.Descendants<NoProof>().ToArray())
                {
                    noProof.Remove();
                    Report.NoProofRemoved++;
                }
            if (Report.Changes == before) continue;
            root.Save();
            Report.PartsChanged++;
        }
    }

    private void RemoveGoBackBookmarks(OpenXmlElement root)
    {
        // Match within a part, before paragraph processing: ranges can span paragraphs.
        // Leave malformed/ambiguous ranges intact rather than deleting another bookmark's end.
        var ranges = root.Descendants().Where(e => e is BookmarkStart or BookmarkEnd).ToArray();
        var order = ranges.Select((element, index) => (element, index)).ToDictionary(p => p.element, p => p.index);
        var starts = ranges.OfType<BookmarkStart>().Where(b => BookmarkId(b.Id?.Value).HasValue)
            .GroupBy(b => BookmarkId(b.Id?.Value)!.Value).ToDictionary(g => g.Key, g => g.ToArray());
        var ends = ranges.OfType<BookmarkEnd>().Where(b => BookmarkId(b.Id?.Value).HasValue)
            .GroupBy(b => BookmarkId(b.Id?.Value)!.Value).ToDictionary(g => g.Key, g => g.ToArray());
        foreach (var group in starts)
        {
            if (group.Value.Length != 1 || group.Value[0].Name?.Value != "_GoBack" ||
                !ends.TryGetValue(group.Key, out var matchingEnds) || matchingEnds.Length != 1 ||
                order[matchingEnds[0]] < order[group.Value[0]])
                continue;
            group.Value[0].Remove();
            matchingEnds[0].Remove();
            Report.GoBackBookmarksRemoved++;
        }
    }

    // Numeric spellings such as 01 and 1 identify the same range. Unsupported IDs stay untouched.
    private static long? BookmarkId(string? value) => long.TryParse(value, System.Globalization.NumberStyles.Integer,
        System.Globalization.CultureInfo.InvariantCulture, out var id) && id >= 0 ? id : null;

    private static IEnumerable<OpenXmlPart> EnumerateParts(IEnumerable<OpenXmlPart> parts, HashSet<Uri> visited)
    {
        foreach (var part in parts)
        {
            if (!visited.Add(part.Uri)) continue;
            yield return part;
            foreach (var child in EnumerateParts(part.Parts.Select(p => p.OpenXmlPart), visited)) yield return child;
        }
    }

    internal void ProcessParagraph(Paragraph paragraph)
    {
        Report.ParagraphsVisited++;
        if (_options.RemoveRsidInfo) RemoveRsidAttributes(paragraph);
        ProcessContainer(paragraph);
    }

    private static readonly HashSet<string> RsidAttributeNames = new(StringComparer.Ordinal) {
        "rsid", "rsidDel", "rsidP", "rsidR", "rsidRDefault", "rsidRPr", "rsidSect", "rsidTr"
    };

    private void RemoveRsidAttributes(OpenXmlElement root)
    {
        foreach (var element in new[] { root }.Concat(root.Descendants()))
            foreach (var attribute in element.GetAttributes().Where(a =>
                a.NamespaceUri == WordNamespace && RsidAttributeNames.Contains(a.LocalName)).ToArray())
            {
                element.RemoveAttribute(attribute.LocalName, attribute.NamespaceUri);
                Report.RsidAttributesRemoved++;
            }
    }

    private void ProcessContainer(OpenXmlCompositeElement container)
    {
        Run? previous = null;
        foreach (var child in container.ChildElements.ToArray())
        {
            if (child is ProofError && _options.RemoveProofErrors)
            {
                child.Remove();
                Report.ProofErrorsRemoved++;
                continue;
            }
            if (child is not Run run)
            {
                previous = null;
                if (child is Hyperlink link) ProcessContainer(link);
                else if (child is SdtRun sdt && sdt.SdtContentRun != null) ProcessContainer(sdt.SdtContentRun);
                else if (child is CustomXmlRun custom) ProcessContainer(custom);
                continue;
            }

            if (_options.RemoveNoProof && run.RunProperties is RunProperties properties)
            {
                bool removed = false;
                foreach (var noProof in properties.Elements<NoProof>().ToArray())
                {
                    noProof.Remove();
                    Report.NoProofRemoved++;
                    removed = true;
                }
                if (removed && !properties.HasChildren && properties.GetAttributes().Count == 0)
                    properties.Remove();
            }
            bool eligible = IsEligible(run);
            if (!_options.MergeEquivalentRuns || !eligible)
            {
                previous = null;
                continue;
            }
            if (previous != null && string.Equals(previous.RunProperties?.OuterXml, run.RunProperties?.OuterXml, StringComparison.Ordinal))
            {
                foreach (var text in run.Elements<Text>()) previous.AppendChild(text.CloneNode(true));
                run.Remove();
                Report.RunsMerged++;
            }
            else previous = run;
        }
        if (_options.ConsolidateTextNodes)
            foreach (var run in container.Elements<Run>())
                if (IsEligible(run)) ConsolidateText(run);
    }

    private static bool IsEligible(Run run)
    {
        if (run.GetAttributes().Count != 0 || run.Elements<RunProperties>().Skip(1).Any()) return false;
        bool hasText = false;
        foreach (var child in run.ChildElements)
        {
            if (child is RunProperties properties)
            {
                if (properties.GetAttributes().Count != 0 || properties.ChildElements.Any(p =>
                    p.NamespaceUri != WordNamespace || !OrdinaryRunProperties.Contains(p.LocalName) ||
                    p.HasChildren || p.ExtendedAttributes.Any() ||
                    p.GetAttributes().Any(a => a.NamespaceUri != WordNamespace))) return false;
            }
            else if (child is Text text && text.Text.Length != 0 && HasOnlySpaceAttribute(text)) hasText = true;
            else return false;
        }
        return hasText;
    }

    private void ConsolidateText(Run run)
    {
        Text? first = null;
        StringBuilder? combined = null;
        bool preserve = false;
        void Flush()
        {
            if (first != null && combined != null)
            {
                first.Text = combined.ToString();
                if (preserve) first.Space = SpaceProcessingModeValues.Preserve;
            }
            first = null;
            combined = null;
            preserve = false;
        }
        foreach (var child in run.ChildElements.ToArray())
        {
            if (child is not Text text || !HasOnlySpaceAttribute(text) || text.Text.Length == 0 ||
                (!PreservesSpace(text) && HasEdgeSpace(text.Text)))
            {
                Flush();
                continue;
            }
            if (first == null) { first = text; preserve = PreservesSpace(text); continue; }
            combined ??= new StringBuilder(first.Text);
            combined.Append(text.Text);
            preserve |= PreservesSpace(text);
            text.Remove();
            Report.TextNodesMerged++;
        }
        Flush();
    }

    private static bool HasOnlySpaceAttribute(Text text) => text.GetAttributes()
        .All(a => a.LocalName == "space" && a.NamespaceUri == XmlNamespace);

    private static bool PreservesSpace(OpenXmlElement element)
    {
        for (OpenXmlElement? current = element; current != null; current = current.Parent)
        {
            var space = current.GetAttributes().FirstOrDefault(a => a.LocalName == "space" && a.NamespaceUri == XmlNamespace);
            if (!string.IsNullOrEmpty(space.Value)) return space.Value == "preserve";
        }
        return false;
    }

    private static bool HasEdgeSpace(string value) => IsXmlSpace(value[0]) || IsXmlSpace(value[value.Length - 1]);
    private static bool IsXmlSpace(char c) => c is ' ' or '\t' or '\r' or '\n';
}

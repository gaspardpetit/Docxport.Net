using System.IO.Compression;
using System.Text;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Wasm;
using DocxportNet.Fields;
using DocxportNet.Fields.Resolution;

namespace DocxportNet.Tests;

public sealed class DocxSimplificationTests
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void MergesEquivalentTextWithoutChangingStylesOrUnrelatedParts()
    {
        byte[] input = Create(new Paragraph(Bold("Hello ", true), Bold("world")));
        var original = input.ToArray();
        var result = DxpDocxSimplifier.Simplify(input);
        using var doc = Open(result.DocumentBytes);
        var run = Assert.Single(doc.MainDocumentPart!.Document.Body!.Descendants<Run>());
        Assert.NotNull(run.RunProperties!.Bold);
        var text = Assert.Single(run.Elements<Text>());
        Assert.Equal("Hello world", text.Text);
        Assert.Equal(SpaceProcessingModeValues.Preserve, text.Space!.Value);
        Assert.Equal(1, result.Report.RunsMerged);
        Assert.Equal(1, result.Report.TextNodesMerged);
        Assert.Equal(1, result.Report.PartsChanged);
        Assert.Equal(original, input);
        var beforeParts = Parts(input);
        var afterParts = Parts(result.DocumentBytes);
        Assert.Equal(beforeParts.Keys.Order(), afterParts.Keys.Order());
        foreach (var part in beforeParts.Keys.Where(p => p != "word/document.xml"))
            Assert.Equal(beforeParts[part], afterParts[part]);
        Assert.Empty(new OpenXmlValidator().Validate(doc));
        var second = DxpDocxSimplifier.Simplify(result.DocumentBytes);
        Assert.Equal(result.DocumentBytes, second.DocumentBytes);
        Assert.Equal(0, second.Report.RunsMerged);
        Assert.Equal(0, second.Report.TextNodesMerged);
        Assert.Equal(0, second.Report.PartsChanged);
    }

    [Fact]
    public void KeepsExplicitAndInheritedFormattingDistinct()
    {
        var p = new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "BoldStyle" }),
            new Run(new Text("inherited")), Bold("explicit"));
        byte[] input = Create(p);
        var result = DxpDocxSimplifier.Simplify(input);
        Assert.Equal(input, result.DocumentBytes);
        Assert.Equal(0, result.Report.RunsMerged);
    }

    [Theory]
    [InlineData("spacing")]
    [InlineData("kern")]
    [InlineData("position")]
    [InlineData("fitText")]
    [InlineData("w")]
    [InlineData("rtl")]
    [InlineData("cs")]
    [InlineData("shd")]
    public void LeavesBoundarySensitiveRunsUntouched(string property)
    {
        var payload = property == "shd" ? "<w:shd w:val='clear' w:fill='FFFF00'/>" : $"<w:{property} w:val='20'/>";
        Run Sensitive(string text) => new(new RunProperties($"<w:rPr xmlns:w='{W}'>{payload}</w:rPr>"), new Text(text));
        byte[] input = Create(new Paragraph(Sensitive("A"), Sensitive("B")));
        Assert.Equal(input, DxpDocxSimplifier.Simplify(input).DocumentBytes);
    }

    [Fact]
    public void PreservesRunAndTextAttributesAndUnknownMarkup()
    {
        var first = new Run(new Text("A")) { RsidRunAddition = "00000001" };
        var second = new Run(new Text("B")) { RsidRunAddition = "00000002" };
        var text = new Text("C");
        text.SetAttribute(new OpenXmlAttribute("ext", "meaning", "urn:example", "keep"));
        var opaque = new OpenXmlUnknownElement("ext", "opaque", "urn:example") { InnerXml = "<ext:value xmlns:ext='urn:example'>Keep</ext:value>" };
        byte[] input = Create(new Paragraph(first, second, new Run(text, new Text("D")), opaque));
        var result = DxpDocxSimplifier.Simplify(input);
        Assert.Equal(input, result.DocumentBytes);
        using var doc = Open(result.DocumentBytes);
        Assert.Equal(opaque.OuterXml, doc.MainDocumentPart!.Document.Body!.Descendants<OpenXmlUnknownElement>().First().OuterXml);
    }

    [Fact]
    public void LeavesUnknownAttributesOnKnownPropertiesUntouched()
    {
        var properties = new RunProperties(new Bold());
        properties.Bold!.SetAttribute(new OpenXmlAttribute("w", "futureFlag", W, "keep"));
        var input = Create(new Paragraph(new Run(properties, new Text("A")),
            new Run(properties.CloneNode(true), new Text("B"))));
        Assert.Equal(input, DxpDocxSimplifier.Simplify(input).DocumentBytes);
    }

    [Fact]
    public void KeepsStructuralBoundariesAndSeparateRevisionIdentities()
    {
        var deletion1 = new DeletedRun(new Run(new DeletedText("old1"))) { Id = "1", Author = "Editor" };
        var deletion2 = new DeletedRun(new Run(new DeletedText("old2"))) { Id = "2", Author = "Editor" };
        var link = new Hyperlink(Bold("link"), Bold("text")) { Anchor = "keep" };
        var field = new SimpleField(new Run(new Text("cached"))) { Instruction = " REF keep " };
        var p = new Paragraph(Bold("before"), new BookmarkStart { Name = "keep", Id = "3" }, Bold("after"),
            new BookmarkEnd { Id = "3" }, link, deletion1, deletion2, field,
            new Run(new TabChar()), new Run(new Break()), new Run(new SoftHyphen()), new Run(new NoBreakHyphen()));
        var result = DxpDocxSimplifier.Simplify(Create(p));
        using var doc = Open(result.DocumentBytes);
        var output = doc.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single();
        Assert.Equal("before", output.Elements<Run>().First().InnerText);
        Assert.Equal("after", output.Elements<Run>().Skip(1).First().InnerText);
        Assert.Single(output.Elements<Hyperlink>());
        Assert.Single(output.Elements<Hyperlink>().Single().Elements<Run>());
        Assert.Equal(new[] { "1", "2" }, output.Elements<DeletedRun>().Select(r => r.Id!.Value));
        Assert.Equal(field.OuterXml, output.Elements<SimpleField>().Single().OuterXml);
        Assert.Single(output.Descendants<TabChar>());
        Assert.Single(output.Descendants<Break>());
        Assert.Single(output.Descendants<SoftHyphen>());
        Assert.Single(output.Descendants<NoBreakHyphen>());
        Assert.Equal(1, result.Report.RunsMerged);
    }

    [Fact]
    public void RetainsAmbiguousDefaultWhitespaceWhileMergingOnlyRunShells()
    {
        var result = DxpDocxSimplifier.Simplify(Create(new Paragraph(new Run(new Text("A ")), new Run(new Text(" B")))));
        using var doc = Open(result.DocumentBytes);
        var run = Assert.Single(doc.MainDocumentPart!.Document.Body!.Descendants<Run>());
        Assert.Equal(new[] { "A ", " B" }, run.Elements<Text>().Select(t => t.Text));
        Assert.All(run.Elements<Text>(), t => Assert.Null(t.Space));
        Assert.Equal(0, result.Report.TextNodesMerged);
    }

    [Fact]
    public void HonorsInheritedXmlSpace()
    {
        var p = new Paragraph(new Run(new Text(" A "), new Text(" B ")));
        p.SetAttribute(new OpenXmlAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve"));
        using var doc = Open(DxpDocxSimplifier.Simplify(Create(p)).DocumentBytes);
        var text = Assert.Single(doc.MainDocumentPart!.Document.Body!.Descendants<Text>());
        Assert.Equal(" A  B ", text.Text);
        Assert.Equal(SpaceProcessingModeValues.Preserve, text.Space!.Value);
    }

    [Fact]
    public void OptionsAreIndependentAndDisabledCleanupIsByteIdentical()
    {
        byte[] input = Create(new Paragraph(new Run(new Text("A"), new Text("B")), new Run(new Text("C"))));
        var disabled = DxpDocxSimplifier.Simplify(input, new() { MergeEquivalentRuns = false, ConsolidateTextNodes = false });
        Assert.Equal(input, disabled.DocumentBytes);
        using var textOnly = Open(DxpDocxSimplifier.Simplify(input, new() { MergeEquivalentRuns = false }).DocumentBytes);
        Assert.Equal(2, textOnly.MainDocumentPart!.Document.Body!.Descendants<Run>().Count());
        Assert.Equal(2, textOnly.MainDocumentPart.Document.Body!.Descendants<Text>().Count());
        using var runsOnly = Open(DxpDocxSimplifier.Simplify(input, new() { ConsolidateTextNodes = false }).DocumentBytes);
        Assert.Single(runsOnly.MainDocumentPart!.Document.Body!.Descendants<Run>());
        Assert.Equal(3, runsOnly.MainDocumentPart.Document.Body!.Descendants<Text>().Count());
    }

    [Fact]
    public void ProofingCleanupIsOptionalAndIncludesStyleNoProofOnlyWhenRequested()
    {
        var p = new Paragraph(new Run(new RunProperties(new NoProof()), new Text("A")),
            new ProofError { Type = ProofingErrorValues.SpellStart },
            new Run(new Text("B")), new ProofError { Type = ProofingErrorValues.SpellEnd });
        byte[] input = Create(p, styleNoProof: true);
        Assert.Equal(input, DxpDocxSimplifier.Simplify(input).DocumentBytes);
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveProofErrors = true, RemoveNoProof = true });
        Assert.Equal(2, result.Report.ProofErrorsRemoved);
        Assert.Equal(2, result.Report.NoProofRemoved);
        using var doc = Open(result.DocumentBytes);
        Assert.Empty(doc.MainDocumentPart!.Document.Descendants<ProofError>());
        Assert.Empty(doc.MainDocumentPart.Document.Descendants<NoProof>());
        Assert.Empty(doc.MainDocumentPart.StyleDefinitionsPart!.Styles!.Descendants<NoProof>());
        Assert.Equal("AB", Assert.Single(doc.MainDocumentPart.Document.Body!.Descendants<Run>()).InnerText);
    }

    [Fact]
    public void CoversStoriesAndNestedTextboxParagraphsWithoutFlatteningDrawing()
    {
        byte[] input = Create(new Paragraph(new Run(new Drawing(
            $"<w:drawing xmlns:w='{W}' xmlns:wps='http://schemas.microsoft.com/office/word/2010/wordprocessingShape' xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><wp:inline><wp:extent cx='914400' cy='914400'/><wp:docPr id='1' name='Textbox'/><a:graphic><a:graphicData uri='http://schemas.microsoft.com/office/word/2010/wordprocessingShape'><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>X</w:t></w:r><w:r><w:t>Y</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>"))));
        using var memory = new MemoryStream();
        memory.Write(input);
        using (var document = WordprocessingDocument.Open(memory, true))
        {
            var main = document.MainDocumentPart!;
            main.AddNewPart<HeaderPart>().Header = new Header(Pair());
            main.AddNewPart<FooterPart>().Footer = new Footer(Pair());
            main.AddNewPart<FootnotesPart>().Footnotes = new Footnotes(new Footnote(Pair()) { Id = 1 });
            main.AddNewPart<EndnotesPart>().Endnotes = new Endnotes(new Endnote(Pair()) { Id = 1 });
            main.AddNewPart<WordprocessingCommentsPart>().Comments = new Comments(new Comment(Pair()) { Id = "1", Author = "Editor" });
        }
        var result = DxpDocxSimplifier.Simplify(memory.ToArray());
        Assert.Equal(6, result.Report.RunsMerged);
        Assert.Equal(6, result.Report.PartsChanged);
        using var doc = Open(result.DocumentBytes);
        Assert.Single(doc.MainDocumentPart!.Document.Descendants<Drawing>());
        Assert.Equal("XY", doc.MainDocumentPart.Document.InnerText);
        static Paragraph Pair() => new(new Run(new Text("X")), new Run(new Text("Y")));
    }

    [Fact]
    public void WasmJsonContractMatchesCSharpAndAcceptsFutureOptions()
    {
        byte[] input = Create(new Paragraph(Bold("A"), Bold("B")));
        var expected = DxpDocxSimplifier.Simplify(input);
        using var json = JsonDocument.Parse(BrowserExports.SimplifyDocxForTests(input, "{\"futureFilter\":true}"));
        var actual = Convert.FromBase64String(json.RootElement.GetProperty("documentBytes").GetString()!);
        using var doc = Open(actual);
        Assert.Single(doc.MainDocumentPart!.Document.Descendants<Run>());
        Assert.Equal(expected.Report.RunsMerged, json.RootElement.GetProperty("report").GetProperty("runsMerged").GetInt32());
        using var disabled = JsonDocument.Parse(BrowserExports.SimplifyDocxForTests(input,
            "{\"mergeEquivalentRuns\":false,\"consolidateTextNodes\":false}"));
        Assert.Equal(input, Convert.FromBase64String(disabled.RootElement.GetProperty("documentBytes").GetString()!));
        Assert.Throws<JsonException>(() => BrowserExports.SimplifyDocxForTests(input, "{\"mergeEquivalentRuns\":\"yes\"}"));
    }

    [Fact]
    public void RebuiltDocxHasOptInParagraphSimplificationWithoutChangingFieldPolicy()
    {
        byte[] input = Create(new Paragraph(Bold("A"), Bold("B"), new SimpleField(new Run(new Text("cached"))) { Instruction = " PAGE " }));
        var off = DxpDocxExport.Export(input, new() { FieldEvalMode = DxpFieldEvalExportMode.None });
        var on = DxpDocxExport.Export(input, new() { FieldEvalMode = DxpFieldEvalExportMode.None, DocxSimplification = new() });
        using var before = Open(off);
        using var after = Open(on);
        Assert.Equal(2, before.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single().Elements<Run>().Count());
        Assert.Single(after.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single().Elements<Run>());
        Assert.Equal(before.MainDocumentPart.Document.Descendants<SimpleField>().Single().OuterXml,
            after.MainDocumentPart.Document.Descendants<SimpleField>().Single().OuterXml);
    }

    [Theory]
    [InlineData("resolved")]
    [InlineData("Street\r\nSuite\nCity")]
    public void SimplifiesEvaluatedFieldOutputWithoutChangingTextOrParagraphs(string value)
    {
        var input = Create(new Paragraph(Bold("A"), Bold("B"),
            new SimpleField(new Run(new Text("cached"))) { Instruction = " DOCVARIABLE Name " }));
        byte[] Export(bool simplify)
        {
            var eval = new DxpFieldEval();
            eval.Context.SetDocVariable("Name", value);
            return DxpDocxExport.Export(input, new() {
                FieldEvalMode = DxpFieldEvalExportMode.Evaluate,
                DocxSimplification = simplify ? new() : null
            }, fieldEval: eval);
        }
        using var before = Open(Export(false));
        var simplified = Export(true);
        using var after = Open(simplified);
        Assert.Equal(before.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(p => p.InnerText),
            after.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Select(p => p.InnerText));
        Assert.Empty(after.MainDocumentPart.Document.Descendants<SimpleField>());
        Assert.Contains(value.Split('\n').Last(), after.MainDocumentPart.Document.InnerText);
        Assert.Empty(new OpenXmlValidator().Validate(after));
        Assert.Equal(0, DxpDocxSimplifier.Simplify(simplified).Report.RunsMerged);
    }

    [Fact]
    public void StructuredFieldResultsRemainValidAndAreNotEvaluatedTwice()
    {
        var input = Create(new Paragraph(Bold("A"), Bold("B"),
            new SimpleField(new Run(new Text("cached"))) { Instruction = " DATABASE \\s \"SELECT Value FROM Items\" \\h " },
            Bold("C"), Bold("D")));
        var provider = new DatabaseProvider();
        var eval = new DxpFieldEval();
        eval.Context.DatabaseProvider = provider;
        var bytes = DxpDocxExport.Export(input, new() {
            FieldEvalMode = DxpFieldEvalExportMode.Evaluate, DocxSimplification = new()
        }, fieldEval: eval);
        using var output = Open(bytes);
        Assert.Equal(1, provider.Calls);
        Assert.Equal("Valuealpha", Assert.Single(output.MainDocumentPart!.Document.Descendants<Table>()).InnerText);
        Assert.Contains("AB", output.MainDocumentPart.Document.InnerText);
        Assert.Contains("CD", output.MainDocumentPart.Document.InnerText);
        Assert.Empty(new OpenXmlValidator().Validate(output));
        Assert.Equal(0, DxpDocxSimplifier.Simplify(bytes).Report.RunsMerged);
    }

    [Fact]
    public void LargeFragmentedParagraphConsolidatesInOnePass()
    {
        var paragraph = new Paragraph(Enumerable.Range(0, 2000).Select(_ => new Run(new Text("x"))));
        var result = DxpDocxSimplifier.Simplify(Create(paragraph));
        Assert.Equal(1999, result.Report.RunsMerged);
        Assert.Equal(1999, result.Report.TextNodesMerged);
        using var doc = Open(result.DocumentBytes);
        Assert.Equal(new string('x', 2000), Assert.Single(doc.MainDocumentPart!.Document.Descendants<Text>()).Text);
    }

    private sealed class DatabaseProvider : IDatabaseFieldProvider
    {
        public int Calls { get; private set; }
        public Task<DxpDatabaseResult?> ExecuteAsync(DxpDatabaseRequest request, CancellationToken cancellationToken)
        {
            Calls++;
            return Task.FromResult<DxpDatabaseResult?>(new DxpDatabaseResult(
                [new DxpDatabaseColumn("Value")], [new DxpFieldValue?[] { new("alpha") }]));
        }
    }

    [Fact]
    public void FileApiPreservesSourceAndRejectsSamePath()
    {
        var directory = Path.Combine(Path.GetTempPath(), "docx-simplification-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var source = Path.Combine(directory, "in.docx");
            var output = Path.Combine(directory, "nested", "out.docx");
            var bytes = Create(new Paragraph(Bold("A"), Bold("B")));
            File.WriteAllBytes(source, bytes);
            var result = DxpDocxSimplifier.Simplify(source, output);
            Assert.Equal(bytes, File.ReadAllBytes(source));
            Assert.Equal(result.DocumentBytes, File.ReadAllBytes(output));
            Assert.Throws<ArgumentException>(() => DxpDocxSimplifier.Simplify(source, source));
        }
        finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void RejectsMissingInput()
    {
        Assert.Throws<ArgumentNullException>(() => DxpDocxSimplifier.Simplify((byte[])null!));
        Assert.Throws<ArgumentException>(() => DxpDocxSimplifier.Simplify(Array.Empty<byte>()));
    }

    [Fact]
    public void RsidCleanupIsOptInEnablesMergingAndPreservesRevisionMetadata()
    {
        var p = new Paragraph($"<w:p xmlns:w='{W}' w:rsidP='00000001'><w:r w:rsidR='00000002'><w:t>A</w:t></w:r><w:r w:rsidR='00000003'><w:t>B</w:t></w:r><w:ins w:id='7' w:author='Author' w:date='2026-01-01T00:00:00Z'><w:r w:rsidR='00000004'><w:t>C</w:t></w:r></w:ins></w:p>");
        var input = Create(p);
        Assert.Equal(input, DxpDocxSimplifier.Simplify(input).DocumentBytes);
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveRsidInfo = true });
        using var json = JsonDocument.Parse(BrowserExports.SimplifyDocxForTests(input, "{\"removeRsidInfo\":true}"));
        Assert.Equal(4, json.RootElement.GetProperty("report").GetProperty("rsidAttributesRemoved").GetInt32());
        Assert.Equal(0, json.RootElement.GetProperty("report").GetProperty("rsidElementsRemoved").GetInt32());
        using var browserDoc = Open(Convert.FromBase64String(json.RootElement.GetProperty("documentBytes").GetString()!));
        Assert.Equal("ABC", browserDoc.MainDocumentPart!.Document.InnerText);
        Assert.Equal(4, result.Report.RsidAttributesRemoved);
        Assert.Equal(0, result.Report.RsidElementsRemoved);
        Assert.Equal(1, result.Report.RunsMerged);
        using var doc = Open(result.DocumentBytes);
        var output = doc.MainDocumentPart!.Document.Descendants<Paragraph>().Single();
        Assert.Equal("ABC", output.InnerText);
        var revision = Assert.Single(output.Elements<InsertedRun>());
        Assert.Equal("7", revision.Id!.Value);
        Assert.Equal("Author", revision.Author!.Value);
        Assert.Equal(new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc), revision.Date!.Value);
        Assert.Empty(new OpenXmlValidator().Validate(doc));
        var twice = DxpDocxSimplifier.Simplify(result.DocumentBytes, new() { RemoveRsidInfo = true });
        Assert.Equal(result.DocumentBytes, twice.DocumentBytes);
        Assert.Equal(0, twice.Report.RsidAttributesRemoved);
        Assert.Equal(0, twice.Report.PartsChanged);
        var exported = DxpDocxExport.Export(input, new() {
            FieldEvalMode = DxpFieldEvalExportMode.None, DocxSimplification = new() { RemoveRsidInfo = true }
        });
        Assert.Equal(0, DxpDocxSimplifier.Simplify(exported, new() { RemoveRsidInfo = true }).Report.RsidAttributesRemoved);
    }

    [Fact]
    public void RsidCleanupCoversPartsAndPreservesOtherNamespacesAndAttributes()
    {
        var attributes = string.Join(" ", new[] { "rsid", "rsidDel", "rsidP", "rsidR", "rsidRDefault", "rsidRPr", "rsidSect", "rsidTr" }
            .Select(n => $"w:{n}='00000001'"));
        var input = Create(new Paragraph($"<w:p xmlns:w='{W}' xmlns:ext='urn:keep' {attributes} ext:rsidR='keep' w:future='keep'><w:r><w:t>A</w:t></w:r></w:p>"));
        using var stream = new MemoryStream();
        stream.Write(input, 0, input.Length);
        stream.Position = 0;
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var main = doc.MainDocumentPart!;
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings($"<w:settings xmlns:w='{W}'><w:rsids><w:rsidRoot w:val='00000001'/><w:rsid w:val='00000001'/></w:rsids></w:settings>");
            main.AddNewPart<HeaderPart>().Header = new Header($"<w:hdr xmlns:w='{W}'><w:p w:rsidR='00000001'><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>");
            main.StyleDefinitionsPart!.Styles!.Append(new Style($"<w:style xmlns:w='{W}' w:type='character' w:styleId='Extra'><w:rsid w:val='00000001'/></w:style>"));
        }
        input = stream.ToArray();
        Assert.Equal(input, DxpDocxSimplifier.Simplify(input).DocumentBytes);
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveRsidInfo = true, MergeEquivalentRuns = false, ConsolidateTextNodes = false });
        Assert.Equal(9, result.Report.RsidAttributesRemoved);
        Assert.Equal(2, result.Report.RsidElementsRemoved);
        Assert.Equal(4, result.Report.PartsChanged);
        using var output = Open(result.DocumentBytes);
        Assert.Empty(output.MainDocumentPart!.DocumentSettingsPart!.Settings!.ChildElements);
        var paragraph = output.MainDocumentPart.Document.Descendants<Paragraph>().Single();
        Assert.Equal("keep", paragraph.GetAttribute("rsidR", "urn:keep").Value);
        Assert.Equal("keep", paragraph.GetAttribute("future", W).Value);
        Assert.DoesNotContain("rsid", output.MainDocumentPart.StyleDefinitionsPart!.Styles!.OuterXml);
        var before = Parts(input);
        var after = Parts(result.DocumentBytes);
        foreach (var name in before.Keys.Where(n => n != "word/document.xml" && n != "word/settings.xml" && n != "word/styles.xml" && !n.StartsWith("word/header")))
            Assert.Equal(before[name], after[name]);
    }

    private static Run Bold(string value, bool preserve = false) => new(new RunProperties(new Bold()),
        new Text(value) { Space = preserve ? SpaceProcessingModeValues.Preserve : null });

    private static byte[] Create(Paragraph paragraph, bool styleNoProof = false)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(paragraph));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                $"<w:styles xmlns:w='{W}'><w:style w:type='paragraph' w:styleId='BoldStyle'><w:rPr><w:b/>{(styleNoProof ? "<w:noProof/>" : "")}</w:rPr></w:style></w:styles>");
            using var data = new MemoryStream(Encoding.UTF8.GetBytes("<data xmlns='urn:keep'>unchanged</data>"));
            main.AddCustomXmlPart(CustomXmlPartType.CustomXml).FeedData(data);
            using var image = new MemoryStream(Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aH1sAAAAASUVORK5CYII="));
            main.AddImagePart(ImagePartType.Png).FeedData(image);
        }
        return stream.ToArray();
    }

    private static WordprocessingDocument Open(byte[] bytes) => WordprocessingDocument.Open(new MemoryStream(bytes), false);

    private static Dictionary<string, byte[]> Parts(byte[] bytes)
    {
        using var zip = new ZipArchive(new MemoryStream(bytes));
        return zip.Entries.ToDictionary(e => e.FullName, e => {
            using var source = e.Open();
            using var target = new MemoryStream();
            source.CopyTo(target);
            return target.ToArray();
        });
    }
}

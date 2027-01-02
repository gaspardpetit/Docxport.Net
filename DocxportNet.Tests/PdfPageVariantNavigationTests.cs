using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Fields;
using DocxportNet.Visitors.Pdf;
using PdfSharp.Fonts;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using MathWord = DocumentFormat.OpenXml.Math;

namespace DocxportNet.Tests;

public sealed class PdfPageVariantNavigationTests
{
    public static IEnumerable<object[]> LinkCases()
    {
        foreach (var mode in new[] { DxpFieldEvalExportMode.None, DxpFieldEvalExportMode.Cache, DxpFieldEvalExportMode.Evaluate })
            foreach (var kind in new[] { "REF", "PAGEREF", "hyperlink" })
                foreach (var simple in kind == "hyperlink" ? new[] { true } : new[] { false, true })
                    yield return new object[] { mode, kind, simple };
    }

    [Theory]
    [MemberData(nameof(LinkCases))]
    public void PageSpecificHeadersPreserveForwardAndBackwardBookmarkLinks(DxpFieldEvalExportMode mode,
        string kind, bool simple)
    {
        var bytes = Render(Create(kind, simple), mode);
        AssertNavigation(bytes);
    }

    [Theory]
    [InlineData("strike")]
    [InlineData("math")]
    [InlineData("list")]
    public void HeaderPageSelectionRetainsNavigationThroughLaterDecorationPasses(string effect)
    {
        var bytes = Render(Create("PAGEREF", simple: true, effect), DxpFieldEvalExportMode.Cache);
        AssertNavigation(bytes);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        if (effect == "strike")
            Assert.Contains(pdf.GetPage(1).Paths, path => path.IsStroked);
        else
            Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled);
        if (effect == "list")
            Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor.ToRGBValues() == (1.0, 0.0, 0.0));
    }

    [Fact]
    public void DestinationsUseTheCoordinatesOfTheSelectedPageVariant()
    {
        var second = string.Join(" ", Enumerable.Repeat("LongHeading", 25));
        var actualBytes = Render(Create("PAGEREF", true, secondTitle: second), DxpFieldEvalExportMode.Cache);
        using var actual = PdfReader.Open(new MemoryStream(actualBytes), PdfDocumentOpenMode.Import);
        foreach (var (name, header) in new[] { ("_First", "First chapter"), ("_Second", second) })
        {
            using var expected = PdfReader.Open(new MemoryStream(Render(Create("PAGEREF", true,
                literalHeader: header, secondTitle: second), DxpFieldEvalExportMode.Cache)), PdfDocumentOpenMode.Import);
            var destination = Destination(actual, name);
            var control = Destination(expected, name);
            Assert.Equal(control.Elements.Skip(1).Select(item => item.ToString()),
                destination.Elements.Skip(1).Select(item => item.ToString()));
        }
    }

    private static void AssertNavigation(byte[] bytes)
    {
        using var document = PdfReader.Open(new MemoryStream(bytes), PdfDocumentOpenMode.Import);
        Assert.Equal(2, document.PageCount);
        Destination(document, "_First");
        Destination(document, "_Second");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Contains("Chapter:Firstchapter", pdf.GetPage(1).Text.Replace(" ", string.Empty));
        Assert.Contains("Chapter:Secondchapter", pdf.GetPage(2).Text.Replace(" ", string.Empty));
        foreach (var (page, target) in new[] { (1, 2), (2, 1) })
        {
            var link = Assert.Single(pdf.GetPage(page).GetAnnotations());
            Assert.Equal(target, Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(link.Action).Destination.PageNumber);
        }
    }

    private static PdfArray Destination(PdfDocument document, string name) =>
        Assert.IsType<PdfArray>(document.Internals.Catalog.Names?.NameTree?.GetValue(name, true));

    [Fact]
    public void SharedProbePreservesLinksWithPageSpecificHeaders()
    {
        var source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            "../../../..", "fixtures", "docx", "probes", "shared-page-specific-header-links.docx"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(File.ReadAllBytes(source), DxpFieldEvalExportMode.Cache));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Chapter:Firstchapter", pdf.GetPage(1).Text.Replace(" ", string.Empty));
        Assert.Contains("Chapter:Secondchapter", pdf.GetPage(2).Text.Replace(" ", string.Empty));
        Assert.Equal(2, Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(
            Assert.Single(pdf.GetPage(1).GetAnnotations()).Action).Destination.PageNumber);
        var backward = pdf.GetPage(2).GetAnnotations().ToArray();
        Assert.Equal(2, backward.Length);
        Assert.All(backward, link => Assert.Equal(1,
            Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(link.Action).Destination.PageNumber));
    }

    private static byte[] Render(byte[] source, DxpFieldEvalExportMode mode)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        return DxpExport.ExportToBytes(source, new DxpFlowPdfVisitor(), new DxpExportOptions { FieldEvalMode = mode });
    }

    private static byte[] Create(string kind, bool simple, string? effect = null,
        string? literalHeader = null, string secondTitle = "Second chapter")
    {
        using var source = new MemoryStream();
        using (var document = WordprocessingDocument.Create(source, WordprocessingDocumentType.Document, true))
        {
            var main = document.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new DocDefaults(new RunPropertiesDefault(new RunPropertiesBaseStyle(
                    new RunFonts { Ascii = "Arial" }, new FontSize { Val = "24" }))),
                new Style(new StyleName { Val = "Visible Heading" }) { StyleId = "Chapter", Type = StyleValues.Paragraph });
            Paragraph Heading(string name, string title, string id, bool pageBreak) => new(
                new ParagraphProperties(new ParagraphStyleId { Val = "Chapter" }, pageBreak ? new PageBreakBefore() : null),
                new BookmarkStart { Name = name, Id = id }, new Run(new Text(title)), new BookmarkEnd { Id = id });
            Paragraph Link(string target)
            {
                if (kind == "hyperlink")
                    return new Paragraph(new Hyperlink(new Run(new Text("Navigate"))) { Anchor = target });
                var instruction = " " + kind + " " + target + " \\h ";
                return simple
                    ? new Paragraph(new SimpleField(new Run(new Text("99"))) { Instruction = instruction })
                    : new Paragraph(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                        new Run(new FieldCode(instruction)), new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                        new Run(new Text("99")), new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            }
            var body = new Body(Heading("_First", "First chapter", "1", false), Link("_Second"));
            if (effect == "strike")
                body.Append(new Paragraph(new Run(new RunProperties(new Strike()), new Text("Decoration"))));
            if (effect == "math")
                body.Append(new Paragraph(new Run(new Text("Calculation ") { Space = SpaceProcessingModeValues.Preserve }),
                    new MathWord.OfficeMath(new MathWord.Fraction(
                        new MathWord.Numerator(new MathWord.Run(new MathWord.Text("1"))),
                        new MathWord.Denominator(new MathWord.Run(new MathWord.Text("2")))))));
            if (effect == "list")
            {
                main.AddNewPart<NumberingDefinitionsPart>().Numbering = new Numbering(
                    new AbstractNum(new Level(new StartNumberingValue { Val = 1 },
                        new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%1." },
                        new NumberingSymbolRunProperties(new Underline { Val = UnderlineValues.Single, Color = "FF0000" }))
                        { LevelIndex = 0 }) { AbstractNumberId = 1 },
                    new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 1 });
                body.Append(new Paragraph(new ParagraphProperties(new NumberingProperties(
                    new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 })), new Run(new Text("Decoration"))));
            }
            body.Append(Heading("_Second", secondTitle, "2", true), Link("_First"));
            var header = main.AddNewPart<HeaderPart>();
            var headerParagraph = new Paragraph(new Run(new Text("Chapter: ") { Space = SpaceProcessingModeValues.Preserve }));
            if (literalHeader != null)
                headerParagraph.Append(new Run(new Text(literalHeader)));
            else
                headerParagraph.Append(new SimpleField(new Run(new Text("First chapter"))) { Instruction = " STYLEREF \"Visible Heading\" " });
            header.Header = new Header(headerParagraph);
            body.Append(new SectionProperties(new HeaderReference { Id = main.GetIdOfPart(header), Type = HeaderFooterValues.Default }));
            main.Document = new Document(body);
        }
        return source.ToArray();
    }
}

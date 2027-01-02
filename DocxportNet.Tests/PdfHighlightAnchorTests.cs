using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Visitors.Pdf;
using PdfSharp.Fonts;
using PdfSharp.Drawing;
using PdfSharp.Pdf;

namespace DocxportNet.Tests;

public sealed class PdfHighlightAnchorTests
{
    public static IEnumerable<object[]> RepeatedCases()
    {
        foreach (var shading in new[] { false, true })
            foreach (var inTable in new[] { false, true })
                foreach (var pageBreak in new[] { false, true })
                    foreach (var selected in new[] { 0, 1 })
                        yield return new object[] { shading, inTable, pageBreak, selected };
    }

    [Theory]
    [MemberData(nameof(RepeatedCases))]
    public void UsesNeighboringParagraphsToSelectRepeatedText(bool shading, bool inTable,
        bool pageBreak, int selected)
    {
        var paragraphs = new[]
        {
            Plain("First source context"), Repeated(selected == 0, shading),
            Plain("Second source context", pageBreak), Repeated(selected == 1, shading),
            Plain("Final source context")
        };
        using var pdf = Export(paragraphs, inTable);
        var words = pdf.GetPages().SelectMany(page => page.GetWords()
            .Where(word => word.Text == "Repeated").Select(word => (page.Number, word.BoundingBox))).ToArray();
        Assert.Equal(2, words.Length);
        var rectangles = pdf.GetPages().SelectMany(page => page.Paths
            .Where(path => path.IsFilled && path.FillColor.ToRGBValues() ==
                (shading ? (0.0, 1.0, 0.0) : (1.0, 1.0, 0.0)))
            .Select(path => (page.Number, Bounds: path.GetBoundingRectangle()!.Value))).ToArray();
        var rectangle = Assert.Single(rectangles);
        Assert.Equal(words[selected].Number, rectangle.Number);
        var word = words[selected].BoundingBox;
        Assert.InRange((word.Left + word.Right) / 2, rectangle.Bounds.Left, rectangle.Bounds.Right);
        Assert.InRange((word.Bottom + word.Top) / 2, rectangle.Bounds.Bottom, rectangle.Bounds.Top);
    }

    [Fact]
    public void RepeatedParagraphsCanUseTheirCompleteSourceSequence()
    {
        using var pdf = Export([Repeated(false, false), Repeated(true, false)], inTable: false);
        var rectangle = Assert.Single(pdf.GetPage(1).Paths.Where(path => path.IsFilled)).GetBoundingRectangle()!.Value;
        var selected = pdf.GetPage(1).GetWords().Last(word => word.Text == "Repeated").BoundingBox;
        Assert.InRange((selected.Bottom + selected.Top) / 2, rectangle.Bottom, rectangle.Top);
    }

    [Fact]
    public void LeavesCrossPageDuplicatesUnpaintedWithoutAnIdentifyingContext()
    {
        var second = Repeated(true, false);
        second.ParagraphProperties = new ParagraphProperties(new PageBreakBefore());
        using var pdf = Export([Repeated(false, false), second], inTable: false);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.All(pdf.GetPages(), page => Assert.Empty(page.Paths.Where(path => path.IsFilled)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OverlappingNormalizedPassagesStillUseTheSourceParagraph(bool shading)
    {
        var selected = Repeated(true, shading);
        selected.Descendants<Text>().Single().Text = "aba";
        using var pdf = Export([Plain("ab"), selected], inTable: false);
        var rectangle = Assert.Single(pdf.GetPage(1).Paths.Where(path => path.IsFilled)).GetBoundingRectangle()!.Value;
        var word = pdf.GetPage(1).GetWords().Single(word => word.Text == "aba").BoundingBox;
        Assert.InRange((word.Bottom + word.Top) / 2, rectangle.Bottom, rectangle.Top);
    }

    [Fact]
    public void UnanchoredOverlappingOccurrencesRemainAmbiguous()
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        using var source = new PdfDocument();
        var page = source.AddPage();
        using (var graphics = XGraphics.FromPdfPage(page))
            graphics.DrawString("ababa", new XFont("Arial", 12), XBrushes.Black, 40, 80);
        using var output = new MemoryStream();
        DxpPdfHighlightOverlay.Save(source, output, [new DxpPdfHighlight("aba", HighlightColorValues.Yellow)]);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(output.ToArray());
        Assert.Empty(pdf.GetPage(1).Paths.Where(path => path.IsFilled));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void NeighboringHighlightBoundsRequireOneCandidateOnOnePage(bool multipleCandidates, bool splitAnchors)
    {
        Paragraph Anchor(string text, bool pageBreak = false) => new(
            new ParagraphProperties(pageBreak ? new PageBreakBefore() : null),
            new Run(new RunProperties(new Highlight { Val = HighlightColorValues.Yellow }), new Text(text)));
        Paragraph Field() => new(new SimpleField(new Run(new Text("99"))) { Instruction = " PAGE " });
        var paragraphs = new List<Paragraph>
            { Repeated(false, true), Anchor("LowerAnchor"), Field(), Repeated(true, true), Field() };
        if (multipleCandidates)
            paragraphs.AddRange([Repeated(false, true), Field()]);
        paragraphs.AddRange([Anchor("UpperAnchor", splitAnchors), Repeated(false, true)]);
        using var pdf = Export(paragraphs.ToArray(), inTable: false);
        var green = pdf.GetPages().SelectMany(page => page.Paths.Where(path => path.IsFilled &&
            path.FillColor.ToRGBValues() == (0.0, 1.0, 0.0))).ToArray();
        if (!multipleCandidates && !splitAnchors)
            Assert.Single(green);
        else
            Assert.Empty(green);
    }

    private static Paragraph Plain(string text, bool pageBreak = false) =>
        new(new ParagraphProperties(pageBreak ? new PageBreakBefore() : null), new Run(new Text(text)));

    [Fact]
    public void SharedProbeColorsOnlyTheSelectedRepeatedOccurrences()
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            "../../../..", "fixtures", "docx", "probes", "shared-repeated-paragraph-highlights.docx"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(source, new DxpFlowPdfVisitor()));
        Assert.Equal(2, pdf.NumberOfPages);
        var fills = pdf.GetPages().SelectMany(page => page.Paths.Where(path => path.IsFilled)).ToArray();
        Assert.Equal(5, fills.Count(path => path.FillColor.ToRGBValues() == (1.0, 1.0, 0.0)));
        Assert.Equal(2, fills.Count(path => path.FillColor.ToRGBValues() == (0.0, 1.0, 0.0)));
    }

    private static Paragraph Repeated(bool selected, bool shading)
    {
        var properties = new RunProperties();
        if (selected)
            properties.Append(shading ? new Shading { Val = ShadingPatternValues.Clear, Fill = "00FF00" } :
                new Highlight { Val = HighlightColorValues.Yellow });
        return new Paragraph(new Run(properties, new Text("Repeated")));
    }

    private static UglyToad.PdfPig.PdfDocument Export(Paragraph[] paragraphs, bool inTable)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        using var source = new MemoryStream();
        using (var document = WordprocessingDocument.Create(source, WordprocessingDocumentType.Document, true))
        {
            var body = new Body();
            if (inTable)
                body.Append(new Table(new TableRow(new TableCell(paragraphs.Cast<OpenXmlElement>()))));
            else
                body.Append(paragraphs);
            document.AddMainDocumentPart().Document = new Document(body);
        }
        return UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(source.ToArray(), new DxpFlowPdfVisitor()));
    }
}

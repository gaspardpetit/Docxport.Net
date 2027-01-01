using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Visitors.Pdf;
using DocxportNet.Fields;
using PdfSharp.Fonts;
using UglyToad.PdfPig.Graphics;

namespace DocxportNet.Tests;

public sealed class PdfUnderlineTests
{
    public static IEnumerable<object[]> StyleCases()
    {
        foreach (var style in new[] { "single", "thick", "double", "dotted", "dash", "wave" })
            foreach (var size in new[] { 8, 12, 24 })
                foreach (var inherited in new[] { false, true })
                    yield return new object[] { style, size, inherited };
    }

    [Theory]
    [MemberData(nameof(StyleCases))]
    public void RendersDistinctStylesBelowTheBaseline(string style, int size, bool inherited)
    {
        using var pdf = Render(style, size, inherited);
        var page = pdf.GetPage(1);
        var strokes = page.Paths.Where(path => path.IsStroked).ToArray();
        Assert.Equal(style == "double" ? 2 : 1, strokes.Length);
        foreach (var stroke in strokes)
        {
            var bounds = stroke.GetBoundingRectangle()!.Value;
            Assert.True(bounds.Top < page.Letters[0].StartBaseLine.Y);
            Assert.InRange(stroke.LineWidth, 0.01, size / 3.0);
            Assert.Equal(style == "wave", bounds.Height > 0.01);
            if (style is "dotted" or "dash")
                Assert.Equal(style == "dotted" ? new[] { 1.44, 1.44 } : new[] { 3.96, 1.92 },
                    stroke.LineDashPattern!.Value.Array);
        }
        if (style == "thick")
        {
            using var single = Render("single", size, inherited);
            Assert.True(strokes[0].LineWidth > Assert.Single(single.GetPage(1).Paths.Where(path => path.IsStroked)).LineWidth);
        }
    }

    [Theory]
    [InlineData("single")]
    [InlineData("double")]
    [InlineData("wave")]
    public void KeepsIndependentColorsAndPlainGaps(string style)
    {
        var paragraph = new Paragraph(
            Styled("Red", style, "FF0000"),
            new Run(new Text(" PlainGap ") { Space = SpaceProcessingModeValues.Preserve }),
            Styled("Green", style, "00FF00"),
            Styled("Blue", style, "0000FF"));
        using var pdf = Export(paragraph);
        var page = pdf.GetPage(1);
        var strokes = page.Paths.Where(path => path.IsStroked).ToArray();
        foreach (var color in new[] { (1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0) })
            Assert.Contains(strokes, stroke => stroke.StrokeColor.ToRGBValues() == color);
        var gap = page.GetWords().Single(word => word.Text == "PlainGap").BoundingBox;
        Assert.DoesNotContain(strokes, stroke =>
            stroke.GetBoundingRectangle() is { } bounds && bounds.Left < gap.Right && bounds.Right > gap.Left);
    }

    [Theory]
    [InlineData("single")]
    [InlineData("thick")]
    [InlineData("double")]
    [InlineData("dotted")]
    [InlineData("dash")]
    [InlineData("wave")]
    public void PreservesStyleAndColorAcrossManualPageBreak(string style)
    {
        var run = Styled("Typography", style, "FF0000");
        run.Append(new Break { Type = BreakValues.Page }, new Text("Typography"));
        using var pdf = Export(new Paragraph(run));
        Assert.Equal(2, pdf.NumberOfPages);
        var first = pdf.GetPage(1).Paths.Where(path => path.IsStroked).ToArray();
        var second = pdf.GetPage(2).Paths.Where(path => path.IsStroked).ToArray();
        Assert.NotEmpty(first);
        Assert.Equal(first.Select(Shape), second.Select(Shape));
    }

    [Fact]
    public void DirectNoneCancelsInheritedDoubleUnderline()
    {
        using var pdf = Render("double", 12, inherited: true, cancel: true);
        Assert.Empty(pdf.GetPage(1).Paths.Where(path => path.IsStroked));
    }

    public static IEnumerable<object[]> FieldCases()
    {
        foreach (var mode in new[] { DxpFieldEvalExportMode.None, DxpFieldEvalExportMode.Cache, DxpFieldEvalExportMode.Evaluate })
            foreach (var simple in new[] { false, true })
                foreach (var reference in new[] { false, true })
                    foreach (var style in new[] { "single", "thick", "double", "dotted", "dash", "wave", "none" })
                        yield return new object[] { mode, simple, reference, style };
    }

    [Theory]
    [MemberData(nameof(FieldCases))]
    public void DynamicPageFieldsKeepUnderlineStyleAndColor(DxpFieldEvalExportMode mode,
        bool simple, bool reference, string style)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        using var source = new MemoryStream();
        using (var document = WordprocessingDocument.Create(source, WordprocessingDocumentType.Document, true))
        {
            var paragraph = new Paragraph();
            var instruction = reference ? " PAGEREF UnderlineTarget \\h " : " PAGE ";
            var result = Styled("99", style, "FF0000");
            if (simple)
                paragraph.Append(new SimpleField(result) { Instruction = instruction });
            else
                paragraph.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(instruction)),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }), result,
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(paragraph,
                new Paragraph(new ParagraphProperties(new PageBreakBefore()),
                    new BookmarkStart { Id = "1", Name = "UnderlineTarget" },
                    new Run(new Text("Target")), new BookmarkEnd { Id = "1" })));
        }
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(source.ToArray(),
            new DxpFlowPdfVisitor(), new DxpExportOptions { FieldEvalMode = mode }));
        var page = pdf.GetPage(1);
        Assert.Equal(reference ? "2" : "1", page.Text.Trim());
        var strokes = page.Paths.Where(path => path.IsStroked).ToArray();
        Assert.Equal(style == "none" ? 0 : style == "double" ? 2 : 1, strokes.Length);
        Assert.All(strokes, stroke =>
        {
            Assert.Equal((1.0, 0.0, 0.0), stroke.StrokeColor.ToRGBValues());
            Assert.Equal(style == "wave", stroke.GetBoundingRectangle()!.Value.Height > 0.01);
            if (style is "dotted" or "dash")
                Assert.Equal(style == "dotted" ? new[] { 1.44, 1.44 } : new[] { 3.96, 1.92 },
                    stroke.LineDashPattern!.Value.Array);
        });
        if (style == "thick")
        {
            using var single = Render("single", 12, inherited: false);
            Assert.True(strokes[0].LineWidth > Assert.Single(single.GetPage(1).Paths.Where(path => path.IsStroked)).LineWidth);
        }
        if (reference)
            Assert.Equal(2, Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(
                Assert.Single(page.GetAnnotations()).Action).Destination.PageNumber);
    }

    [Theory]
    [InlineData("single")]
    [InlineData("thick")]
    [InlineData("double")]
    [InlineData("dotted")]
    [InlineData("dash")]
    [InlineData("wave")]
    public void TextBordersMoveUnderlinesWithTheGlyphs(string style)
    {
        var run = Styled("Typography", style, "FF0000");
        run.RunProperties!.Append(new Border { Val = BorderValues.Single, Color = "0000FF", Size = 12 });
        using var bordered = Export(new Paragraph(run));
        using var plain = Render(style, 12, inherited: false);
        var expectedPage = plain.GetPage(1);
        var actualPage = bordered.GetPage(1);
        var expected = expectedPage.Paths.Where(path => path.IsStroked).ToArray();
        var actual = actualPage.Paths.Where(path => path.IsStroked &&
            path.StrokeColor.ToRGBValues() == (1.0, 0.0, 0.0)).ToArray();
        Assert.Equal(expected.Length, actual.Length);
        for (var index = 0; index < expected.Length; index++)
        {
            var expectedBounds = expected[index].GetBoundingRectangle()!.Value;
            var actualBounds = actual[index].GetBoundingRectangle()!.Value;
            Assert.Equal(expectedBounds.Left - expectedPage.Letters[0].StartBaseLine.X,
                actualBounds.Left - actualPage.Letters[0].StartBaseLine.X, 3);
            Assert.Equal(expectedBounds.Top - expectedPage.Letters[0].StartBaseLine.Y,
                actualBounds.Top - actualPage.Letters[0].StartBaseLine.Y, 3);
        }
    }

    private static object Shape(PdfPath path) =>
        (path.LineWidth, path.StrokeColor.ToRGBValues(), path.GetBoundingRectangle());

    [Fact]
    public void SharedProbeRendersPatternsAndColoredContinuation()
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            "../../../..", "fixtures", "docx", "probes", "shared-underline-styles.docx"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(source, new DxpFlowPdfVisitor()));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Underlinedfields:1,2", string.Concat(pdf.GetPage(1).Text.Where(character => !char.IsWhiteSpace(character))));
        var strokes = pdf.GetPage(1).Paths.Where(path => path.IsStroked).ToArray();
        Assert.Contains(strokes, path => path.LineDashPattern?.Array.SequenceEqual(new[] { 1.44, 1.44 }) == true);
        Assert.Contains(strokes, path => path.LineDashPattern?.Array.SequenceEqual(new[] { 3.96, 1.92 }) == true);
        Assert.Contains(strokes, path => path.GetBoundingRectangle() is { Height: > 0.1 } &&
            path.StrokeColor.ToRGBValues() == (1.0, 0.0, 0.0));
        var continuation = pdf.GetPage(2).Paths.Where(path => path.IsStroked).ToArray();
        Assert.Equal(2, continuation.Length);
        Assert.All(continuation, path =>
        {
            var (red, green, blue) = path.StrokeColor.ToRGBValues();
            Assert.Equal(0, red);
            Assert.InRange(green, 0.50, 0.51);
            Assert.Equal(0, blue);
        });
    }

    private static Run Styled(string text, string style, string color)
    {
        var underline = new Underline { Color = color };
        underline.SetAttribute(new OpenXmlAttribute("w", "val",
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main", style));
        return new Run(new RunProperties(new RunFonts { Ascii = "Arial" },
            new FontSize { Val = "24" }, underline), new Text(text));
    }

    private static UglyToad.PdfPig.PdfDocument Render(string style, int size, bool inherited, bool cancel = false)
    {
        var run = Styled("Typography", style, "FF0000");
        run.RunProperties!.FontSize!.Val = (size * 2).ToString(System.Globalization.CultureInfo.InvariantCulture);
        var properties = new StyleRunProperties();
        if (inherited)
        {
            properties.Append(run.RunProperties.Underline!.CloneNode(true));
            run.RunProperties.Underline = cancel ? new Underline { Val = UnderlineValues.None } : null;
            run.RunProperties.RunStyle = new RunStyle { Val = "Decoration" };
        }
        return Export(new Paragraph(run), new Style
            { StyleId = "Decoration", Type = StyleValues.Character, StyleRunProperties = properties });
    }

    private static UglyToad.PdfPig.PdfDocument Export(Paragraph paragraph, Style? style = null)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        using var source = new MemoryStream();
        using (var document = WordprocessingDocument.Create(source, WordprocessingDocumentType.Document, true))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(paragraph));
            if (style != null)
                main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(style);
        }
        return UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(source.ToArray(), new DxpFlowPdfVisitor()));
    }
}

using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Markdown;
using DocxportNet.Wasm;

namespace DocxportNet.Tests;

public sealed class CachedPageBreakAnnotationTests
{
    private const string HtmlMarker = "dxp-cached-page-break";
    private const string MarkdownMarker = " ⟦cached page break⟧ ";

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void MarkersAreOptInAndStayInsideRunsHyperlinksAndNestedTables(bool markdown, bool rich)
    {
        var input = Create(new Paragraph(new Run(new Text("A"), new LastRenderedPageBreak(), new Text("B"),
                new LastRenderedPageBreak(), new Text("C"))),
            new Paragraph(new Hyperlink(new Run(new Text("LinkA"), new LastRenderedPageBreak(), new Text("LinkB"))) { Anchor = "target" }),
            new Table(new TableRow(new TableCell(
                new Paragraph(new Run(new Text("CellA"), new LastRenderedPageBreak(), new Text("CellB"))),
                new Table(new TableRow(new TableCell(new Paragraph(new Run(new Text("NestedA"), new LastRenderedPageBreak(), new Text("NestedB"))))))),
                new TableCell(new Paragraph(new Run(new Text("Other cell")))))));
        var baseline = Export(input, markdown, rich, false);
        var annotated = Export(input, markdown, rich, true);
        Assert.DoesNotContain(markdown ? "cached page break" : HtmlMarker, baseline);
        Assert.Equal(5, Count(annotated, markdown ? MarkdownMarker : HtmlMarker));
        // No added newlines, table splitting, formatting changes or whitespace outside the cue.
        Assert.Equal(baseline, StripMarkers(annotated, markdown));
        Assert.Equal(Count(baseline, "<table"), Count(annotated, "<table"));
        Assert.Equal(Count(baseline, "<td"), Count(annotated, "<td"));
        if (!markdown)
        {
            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(annotated);
            var markers = html.QuerySelectorAll("span.dxp-cached-page-break");
            Assert.Equal(5, markers.Length);
            Assert.Equal(2, html.QuerySelectorAll("td span.dxp-cached-page-break").Length);
            Assert.Single(html.QuerySelectorAll("a span.dxp-cached-page-break"));
        }
    }

    [Theory]
    [InlineData(false, DxpTrackedChangeMode.AcceptChanges)]
    [InlineData(false, DxpTrackedChangeMode.RejectChanges)]
    [InlineData(false, DxpTrackedChangeMode.InlineChanges)]
    [InlineData(true, DxpTrackedChangeMode.AcceptChanges)]
    [InlineData(true, DxpTrackedChangeMode.RejectChanges)]
    [InlineData(true, DxpTrackedChangeMode.InlineChanges)]
    public void CuesFollowTrackedChangeVisibility(bool markdown, DxpTrackedChangeMode mode)
    {
        var input = Create(new Paragraph(new Run(new Text("Common")),
            new InsertedRun(new Run(new Text("Inserted"), new LastRenderedPageBreak())) { Id = "1", Author = "A" },
            new DeletedRun(new Run(new DeletedText("Deleted"), new LastRenderedPageBreak())) { Id = "2", Author = "A" }));
        var baseline = Export(input, markdown, false, false, mode);
        var annotated = Export(input, markdown, false, true, mode);
        Assert.Equal(mode == DxpTrackedChangeMode.InlineChanges ? 2 : 1,
            Count(annotated, markdown ? MarkdownMarker : HtmlMarker));
        Assert.Equal(baseline, StripMarkers(annotated, markdown));
    }

    [Fact]
    public void MarkdownCodeParagraphsRemainLiteralAndUnchanged()
    {
        var input = Create(new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "Code" }),
            new Run(new Text("Before"), new LastRenderedPageBreak(), new Text("After"))));
        foreach (var rich in new[] { false, true })
        {
            var baseline = Export(input, true, rich, false);
            Assert.Contains(rich ? "<pre><code>" : "```", baseline);
            Assert.Equal(baseline, Export(input, true, rich, true));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GroupedTextboxesKeepTheirOwnInlineCues(bool markdown)
    {
        var drawing = new Drawing("""
            <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
              <wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Boxes"/>
                <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp>
                  <wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>FirstA</w:t><w:lastRenderedPageBreak/><w:t>FirstB</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>
                  <wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>SecondA</w:t><w:lastRenderedPageBreak/><w:t>SecondB</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>
                </wpg:wgp></a:graphicData></a:graphic>
              </wp:inline>
            </w:drawing>
            """);
        var input = Create(new Paragraph(new Run(new Text("Before")), new Run(drawing), new Run(new Text("After"))));
        var annotated = Export(input, markdown, true, true);
        Assert.Equal(2, Count(annotated, markdown ? MarkdownMarker : HtmlMarker));
        Assert.Equal(Export(input, markdown, true, false), StripMarkers(annotated, markdown));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CuesDoNotFlushAlignedTabBuffersOrInventMarkersForExplicitBreaks(bool markdown)
    {
        var input = Create(new Paragraph(new ParagraphProperties(new Tabs(new TabStop { Val = TabStopValues.Right, Position = 2880 })),
            new Run(new Text("Before"), new TabChar(), new Text("AlignedA"), new LastRenderedPageBreak(), new Text("AlignedB"),
                new Break { Type = BreakValues.Page }, new Text("Next"))));
        var annotated = Export(input, markdown, true, true);
        Assert.Equal(1, Count(annotated, markdown ? MarkdownMarker : HtmlMarker));
        Assert.Equal(Export(input, markdown, true, false), StripMarkers(annotated, markdown));
    }

    [Theory]
    [InlineData(BrowserExportFormat.Html)]
    [InlineData(BrowserExportFormat.Markdown)]
    public void BrowserJsonOptionsEnableTheSameCues(BrowserExportFormat format)
    {
        var input = Create(new Paragraph(new Run(new Text("Before"), new LastRenderedPageBreak(), new Text("After"))));
        var output = BrowserExports.Export(input,
            "{\"format\":\"" + format + "\",\"preset\":\"plain\",\"fields\":{\"mode\":\"none\"},\"html\":{\"emitCachedPageBreakAnnotations\":true},\"markdown\":{\"emitCachedPageBreakAnnotations\":true}}",
            null);
        Assert.Contains(format == BrowserExportFormat.Html ? HtmlMarker : MarkdownMarker, output);
    }

    private static int Count(string value, string token) => Regex.Matches(value, Regex.Escape(token)).Count;
    private static string StripMarkers(string value, bool markdown) => markdown
        ? value.Replace(MarkdownMarker, "")
        : Regex.Replace(value, "<span class=\"dxp-cached-page-break\"[^>]*></span>", "");

    private static string Export(byte[] input, bool markdown, bool rich, bool enabled,
        DxpTrackedChangeMode mode = DxpTrackedChangeMode.AcceptChanges)
    {
        var options = new DxpExportOptions { FieldEvalMode = DxpFieldEvalExportMode.None };
        if (markdown)
        {
            var config = rich ? DxpMarkdownVisitorConfig.CreateRichConfig() : DxpMarkdownVisitorConfig.CreatePlainConfig();
            config.EmitCachedPageBreakAnnotations = enabled;
            config.TrackedChangeMode = mode;
            return DxpExport.ExportToString(input, new DxpMarkdownVisitor(config), options);
        }
        var html = rich ? DxpHtmlVisitorConfig.CreateRichConfig() : DxpHtmlVisitorConfig.CreatePlainConfig();
        html.EmitCachedPageBreakAnnotations = enabled;
        html.TrackedChangeMode = mode;
        return DxpExport.ExportToString(input, new DxpHtmlVisitor(html), options);
    }

    private static byte[] Create(params OpenXmlElement[] blocks)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(blocks));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(new Style {
                Type = StyleValues.Paragraph, StyleId = "Code", StyleName = new StyleName { Val = "Code" }
            });
        }
        return stream.ToArray();
    }
}

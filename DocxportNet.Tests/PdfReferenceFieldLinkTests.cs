using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Fields;
using DocxportNet.Fields.Eval;
using DocxportNet.Visitors.Pdf;
using DocxportNet.Walker;
using DocxportNet.Walker.Context;
using PdfSharp.Fonts;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace DocxportNet.Tests;

public sealed class PdfReferenceFieldLinkTests
{
    public static IEnumerable<object[]> ReferenceCases()
    {
        foreach (var kind in new[] { "REF", "PAGEREF" })
            foreach (var simple in new[] { false, true })
                foreach (var mode in new[] { DxpFieldEvalExportMode.None,
                    DxpFieldEvalExportMode.Cache, DxpFieldEvalExportMode.Evaluate })
                    foreach (var forward in new[] { false, true })
                        yield return new object[] { kind, simple, mode, forward };
    }

    [Theory]
    [MemberData(nameof(ReferenceCases))]
    public void LinkedReferencesNavigateToTheirBookmark(string kind, bool simple,
        DxpFieldEvalExportMode mode, bool forward)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var source = Create(kind, simple, forward, linked: true);
        var bytes = DxpExport.ExportToBytes(source, new DxpFlowPdfVisitor(),
            new DxpExportOptions { FieldEvalMode = mode });
        using var pdf = PdfReader.Open(new MemoryStream(bytes), PdfDocumentOpenMode.Import);
        var linkPage = pdf.Pages[forward ? 0 : 1];
        var link = Assert.Single(linkPage.Annotations.Cast<PdfSharp.Pdf.Annotations.PdfAnnotation>());
        Assert.Equal("_RefTarget", link.Elements.GetDictionary("/A")?.Elements.GetString("/D"));
        using var textPdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var parsedLink = Assert.Single(textPdf.GetPage(forward ? 1 : 2).GetAnnotations());
        var action = Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(parsedLink.Action);
        Assert.Equal(forward ? 2 : 1, action.Destination.PageNumber);
        var pageText = textPdf.GetPage(forward ? 1 : 2).Text;
        var expectedText = kind == "PAGEREF" ? forward ? "2" : "1" :
            mode == DxpFieldEvalExportMode.Evaluate ? "TargetValue" : "CachedLink";
        Assert.Contains(expectedText, pageText);
        Assert.Contains("BeforeField", pageText);
        Assert.Contains("AfterField", pageText);
        var bounds = link.Elements.GetRectangle("/Rect");
        var after = Assert.Single(textPdf.GetPage(forward ? 1 : 2).GetWords(),
            word => word.Text == "AfterField");
        Assert.True(bounds.X2 <= after.BoundingBox.Left + 0.1);
    }

    [Theory]
    [MemberData(nameof(ReferenceCases))]
    public void ReferencesWithoutHyperlinkSwitchStayUnlinked(string kind, bool simple,
        DxpFieldEvalExportMode mode, bool forward)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var bytes = DxpExport.ExportToBytes(Create(kind, simple, forward, linked: false),
            new DxpFlowPdfVisitor(), new DxpExportOptions { FieldEvalMode = mode });
        using var pdf = PdfReader.Open(new MemoryStream(bytes), PdfDocumentOpenMode.Import);

        Assert.All(pdf.Pages.Cast<PdfPage>(), page => Assert.Empty(page.Annotations));
    }

    [Theory]
    [InlineData(@" REF anchor \h ", "anchor")]
    [InlineData(@" pageref ""_Ref1"" \H \* MERGEFORMAT ", "_Ref1")]
    [InlineData(@"REF anchor \* ""\h""", null)]
    [InlineData(@"REF anchor \honey", null)]
    [InlineData(@"REF \h", null)]
    [InlineData(@"REF { REF name } \h", null)]
    [InlineData(@"REF anchor { REF other \h }", null)]
    [InlineData(@"HYPERLINK anchor \h", null)]
    [InlineData(@"NOTEREF anchor \h", null)]
    [InlineData(@"REF ""anchor\h""", null)]
    [InlineData("REF anchor \\* \"escaped \\\" quote \\h\"", null)]
    [InlineData(null, null)]
    public void RecognizesOnlyAnExplicitReferenceHyperlinkSwitch(string? instruction, string? expected)
    {
        Assert.Equal(expected != null,
            DxpFieldInstructionClassifier.TryGetHyperlinkedReferenceName(instruction, out var bookmark));
        Assert.Equal(expected ?? string.Empty, bookmark);
    }

    [Fact]
    public void CollectsSplitAndStoryReferencesWithoutJoiningUnrelatedInstructions()
    {
        using var sourceStream = new MemoryStream();
        sourceStream.Write(Create("REF", simple: false, forward: true, linked: true));
        sourceStream.Position = 0;
        using var source = WordprocessingDocument.Open(sourceStream, true);
        var main = source.MainDocumentPart!;
        main.Document.Body!.Append(new Paragraph(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" REF UnlinkedTarget ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text("Unlinked")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" PAGE \\h ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text("1")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
        main.AddNewPart<HeaderPart>().Header = new Header(new Paragraph(
            new SimpleField(new Run(new Text("Header reference")))
                { Instruction = " REF HeaderTarget \\h " }));
        main.AddNewPart<FooterPart>().Footer = new Footer(new Paragraph(
            new SimpleField(new Run(new Text("Footer reference")))
                { Instruction = " PAGEREF FooterTarget \\h " }));

        var context = new DxpDocumentContext(new DxpWalker(), source);

        Assert.Equal(new[] { "FooterTarget", "HeaderTarget", "_RefTarget" },
            context.ReferencedBookmarkAnchors.OrderBy(name => name, StringComparer.Ordinal));
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None)]
    [InlineData(DxpFieldEvalExportMode.Cache)]
    [InlineData(DxpFieldEvalExportMode.Evaluate)]
    public void SharedReferenceProbeResolvesBothDirections(DxpFieldEvalExportMode mode)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            "../../../..", "fixtures", "docx", "probes", "shared-reference-field-hyperlinks.docx"));
        var bytes = DxpExport.ExportToBytes(path, new DxpFlowPdfVisitor(),
            new DxpExportOptions { FieldEvalMode = mode });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);

        Assert.Equal(2, pdf.NumberOfPages);
        var destinations = pdf.GetPage(1).GetAnnotations().Select(annotation =>
            Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(annotation.Action).Destination.PageNumber).ToArray();
        Assert.Equal(new[] { 1, 2 }, destinations);
    }

    private static byte[] Create(string kind, bool simple, bool forward, bool linked)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
        {
            var main = document.AddMainDocumentPart();
            var fieldParagraph = new Paragraph(new Run(new Text("BeforeField ")
                { Space = SpaceProcessingModeValues.Preserve }));
            var instruction = " " + kind + " \"_RefTarget\" " + (linked ? "\\h " : "");
            if (simple)
                fieldParagraph.Append(new SimpleField(new Run(new Text("CachedLink")))
                    { Instruction = instruction });
            else
                fieldParagraph.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(instruction[..3])),
                    new Run(new FieldCode(instruction[3..^2])),
                    new Run(new FieldCode(instruction[^2..])),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("CachedLink")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            fieldParagraph.Append(new Run(new Text(" AfterField") { Space = SpaceProcessingModeValues.Preserve }));
            var target = new Paragraph(new BookmarkStart { Id = "1", Name = "_RefTarget" },
                new Run(new Text("TargetValue")), new BookmarkEnd { Id = "1" });
            var second = forward ? target : fieldParagraph;
            second.PrependChild(new ParagraphProperties(new PageBreakBefore()));
            main.Document = new Document(new Body(forward ? fieldParagraph : target, second));
        }
        return stream.ToArray();
    }
}

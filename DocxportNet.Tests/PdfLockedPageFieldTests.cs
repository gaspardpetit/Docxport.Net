using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Fields;
using DocxportNet.Visitors.Pdf;
using PdfSharp.Fonts;

namespace DocxportNet.Tests;

public sealed class PdfLockedPageFieldTests
{
    public static IEnumerable<object?[]> PageFieldCases()
    {
        foreach (var mode in new[] { DxpFieldEvalExportMode.None,
            DxpFieldEvalExportMode.Cache, DxpFieldEvalExportMode.Evaluate })
            foreach (var simple in new[] { false, true })
                foreach (bool? locked in new bool?[] { null, false, true })
                    foreach (var story in new[] { "body", "header", "footer" })
                        yield return new object?[] { mode, simple, locked, story };
    }

    [Theory]
    [MemberData(nameof(PageFieldCases))]
    public void LockedPageFieldsPreserveEveryCachedRunWithoutLockingFollowingFields(
        DxpFieldEvalExportMode mode, bool simple, bool? locked, string story)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        using var source = new MemoryStream();
        using (var document = WordprocessingDocument.Create(source, WordprocessingDocumentType.Document, true))
        {
            var main = document.AddMainDocumentPart();
            var first = story == "body" ? Fields(simple, locked) : new Paragraph(new Run(new Text("First body")));
            var second = story == "body" ? Fields(simple, locked) : new Paragraph(new Run(new Text("Second body")));
            second.PrependChild(new ParagraphProperties(new PageBreakBefore()));
            var properties = new SectionProperties();
            if (story == "header")
            {
                var header = main.AddNewPart<HeaderPart>();
                header.Header = new Header(Fields(simple, locked));
                properties.Append(new HeaderReference { Id = main.GetIdOfPart(header), Type = HeaderFooterValues.Default });
            }
            if (story == "footer")
            {
                var footer = main.AddNewPart<FooterPart>();
                footer.Footer = new Footer(Fields(simple, locked));
                properties.Append(new FooterReference { Id = main.GetIdOfPart(footer), Type = HeaderFooterValues.Default });
            }
            main.Document = new Document(new Body(first, second, properties));
        }

        var bytes = DxpExport.ExportToBytes(source.ToArray(), new DxpFlowPdfVisitor(),
            new DxpExportOptions { FieldEvalMode = mode });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);

        Assert.Equal(2, pdf.NumberOfPages);
        for (var pageNumber = 1; pageNumber <= 2; pageNumber++)
        {
            var text = string.Concat(pdf.GetPage(pageNumber).Letters.Select(letter => letter.Value));
            var compact = string.Concat(text.Where(character => !char.IsWhiteSpace(character)));
            var expected = locked == true ? "SavedPage" : pageNumber.ToString();
            Assert.Contains($"saved={expected};live={pageNumber};tail", compact);
            Assert.DoesNotContain("OtherPage", text);
        }
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None)]
    [InlineData(DxpFieldEvalExportMode.Cache)]
    [InlineData(DxpFieldEvalExportMode.Evaluate)]
    public void SharedProbePreservesLockedTextAndRefreshesUnlockedControls(DxpFieldEvalExportMode mode)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            "../../../..", "fixtures", "docx", "probes", "shared-locked-page-fields.docx"));
        var bytes = DxpExport.ExportToBytes(path, new DxpFlowPdfVisitor(),
            new DxpExportOptions { FieldEvalMode = mode });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("SavedSimple", pdf.GetPage(1).Text);
        Assert.Contains("SavedComplex", pdf.GetPage(1).Text);
        Assert.DoesNotContain("99", pdf.GetPage(1).Text);
        Assert.DoesNotContain("98", pdf.GetPage(2).Text);
        Assert.EndsWith("2", pdf.GetPage(2).Text.Trim());
    }

    private static Paragraph Fields(bool simple, bool? locked)
    {
        var paragraph = new Paragraph(new Run(new Text("saved=")));
        AppendField(paragraph, simple, locked, "Saved", "Page");
        paragraph.Append(new Run(new Text("; live=") { Space = SpaceProcessingModeValues.Preserve }));
        AppendField(paragraph, simple, false, "Other", "Page");
        paragraph.Append(new Run(new Text("; tail") { Space = SpaceProcessingModeValues.Preserve }));
        return paragraph;
    }

    private static void AppendField(Paragraph paragraph, bool simple, bool? locked, string first, string second)
    {
        if (simple)
        {
            var field = new SimpleField(new Run(new Text(first)), new Run(new Text(second)))
                { Instruction = " PAGE \\* MERGEFORMAT " };
            if (locked.HasValue)
                field.FieldLock = locked.Value;
            paragraph.Append(field);
            return;
        }

        var begin = new FieldChar { FieldCharType = FieldCharValues.Begin };
        if (locked.HasValue)
            begin.FieldLock = locked.Value;
        paragraph.Append(new Run(begin), new Run(new FieldCode(" PA")),
            new Run(new FieldCode("GE \\* MERGEFORMAT ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text(first)), new Run(new Text(second)),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
    }
}

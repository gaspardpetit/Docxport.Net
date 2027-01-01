using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Fields;
using DocxportNet.Visitors.Pdf;
using PdfSharp.Fonts;

namespace DocxportNet.Tests;

public sealed class PdfPageReferenceTests
{
    public static IEnumerable<object[]> ReferenceCases()
    {
        foreach (var mode in Modes)
            foreach (var simple in new[] { false, true })
                foreach (var linked in new[] { false, true })
                    foreach (var forward in new[] { false, true })
                        foreach (var locked in new[] { false, true })
                            yield return new object[] { mode, simple, linked, forward, locked };
    }

    private static DxpFieldEvalExportMode[] Modes =>
        [DxpFieldEvalExportMode.None, DxpFieldEvalExportMode.Cache, DxpFieldEvalExportMode.Evaluate];

    [Theory]
    [MemberData(nameof(ReferenceCases))]
    public void UsesTargetLayoutPageAndPreservesLockedResults(DxpFieldEvalExportMode mode,
        bool simple, bool linked, bool forward, bool locked)
    {
        var bytes = Render(Create(" PAGEREF \"_RefTarget\" " + (linked ? "\\h " : ""),
            simple, locked, forward), mode);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var referencePage = pdf.GetPage(forward ? 1 : 2);
        var text = string.Concat(referencePage.Letters.Select(letter => letter.Value));
        var expected = locked ? "SavedPage" : forward ? "2" : "1";

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains($"BeforeRef={expected};AfterRef", text);
        var annotations = referencePage.GetAnnotations().ToArray();
        if (linked)
        {
            var annotation = Assert.Single(annotations);
            Assert.Equal(forward ? 2 : 1,
                Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(annotation.Action).Destination.PageNumber);
        }
        else
            Assert.Empty(annotations);
    }

    public static IEnumerable<object[]> CachedCases()
    {
        foreach (var mode in Modes)
            foreach (var simple in new[] { false, true })
                foreach (var switches in new[] { @"\p", @"\p \h", @"\* ROMAN", @"\# ""00""", @"\* CHARFORMAT" })
                    yield return new object[] { mode, simple, switches };
    }

    [Theory]
    [MemberData(nameof(CachedCases))]
    public void KeepsCachedSemanticsForOtherSwitches(DxpFieldEvalExportMode mode, bool simple, string switches)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(
            Create(" PAGEREF _RefTarget " + switches, simple, locked: false, forward: true), mode));

        Assert.Contains("BeforeRef=SavedPage;AfterRef", pdf.GetPage(1).Text);
    }

    public static IEnumerable<object[]> NumberingCases()
    {
        foreach (var mode in Modes)
            foreach (var format in new[] { "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter" })
                yield return new object[] { mode, format };
    }

    [Theory]
    [MemberData(nameof(NumberingCases))]
    public void UsesDestinationSectionNumberAndNumeralStyle(DxpFieldEvalExportMode mode, string format)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget \\h ",
            simple: false, locked: false, forward: true, numbering: format), mode));
        var expected = format switch
        {
            "upperRoman" => "VII", "lowerRoman" => "vii",
            "upperLetter" => "G", "lowerLetter" => "g", _ => "7"
        };

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains($"BeforeRef={expected};AfterRef", pdf.GetPage(1).Text);
        var annotation = Assert.Single(pdf.GetPage(1).GetAnnotations());
        Assert.Equal(2, Assert.IsType<UglyToad.PdfPig.Actions.GoToAction>(annotation.Action).Destination.PageNumber);
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None)]
    [InlineData(DxpFieldEvalExportMode.Cache)]
    [InlineData(DxpFieldEvalExportMode.Evaluate)]
    public void MissingTargetRetainsCachedLabel(DxpFieldEvalExportMode mode)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF MissingTarget ",
            simple: true, locked: false, forward: true), mode));

        Assert.Contains("BeforeRef=SavedPage;AfterRef", pdf.GetPage(1).Text);
    }

    public static IEnumerable<object[]> SuppressedTargetCases()
    {
        foreach (var mode in Modes)
            foreach (var simple in new[] { false, true })
                foreach (var forward in new[] { false, true })
                    foreach (var suppression in new[] { "hiddenMark", "deletedEmptyMark",
                        "numberedEmptySection", "trailingNestedTable" })
                        yield return new object[] { mode, simple, forward, suppression };
    }

    [Theory]
    [MemberData(nameof(SuppressedTargetCases))]
    public void SuppressedDestinationsKeepCachedTextAndFormatting(DxpFieldEvalExportMode mode,
        bool simple, bool forward, string suppression)
    {
        using var actual = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget ",
            simple, locked: false, forward, targetVisibility: suppression), mode));
        using var cached = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget ",
            simple, locked: true, forward, targetVisibility: suppression), mode));

        Assert.Contains(actual.GetPages(), page => page.Text.Contains("BeforeRef=SavedPage;AfterRef"));
        Assert.Equal(cached.NumberOfPages, actual.NumberOfPages);
        for (var pageNumber = 1; pageNumber <= actual.NumberOfPages; pageNumber++)
            Assert.Equal(cached.GetPage(pageNumber).Letters.Select(letter =>
                    (letter.Value, FontFace(letter.FontName), letter.PointSize, letter.StartBaseLine, letter.GlyphRectangle)),
                actual.GetPage(pageNumber).Letters.Select(letter =>
                    (letter.Value, FontFace(letter.FontName), letter.PointSize, letter.StartBaseLine, letter.GlyphRectangle)));
    }

    [Theory]
    [InlineData("visibleHiddenMark")]
    [InlineData("visibleDeletedMark")]
    public void VisibleParagraphMarkExceptionsStillRefresh(string visibility)
    {
        foreach (var mode in Modes)
        {
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget ",
                simple: false, locked: false, forward: true, targetVisibility: visibility), mode));

            Assert.Contains("BeforeRef=2;AfterRef", pdf.GetPage(1).Text);
        }
    }

    [Theory]
    [InlineData(@" PAGEREF _RefTarget \* MERGEFORMAT ")]
    [InlineData(@" pageref ""_RefTarget"" \H ")]
    [InlineData(@" PAGEREF _RefTarget\h \* MERGEFORMAT ")]
    public void RecognizesSupportedSwitchVariants(string instruction)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(instruction,
            simple: false, locked: false, forward: true), DxpFieldEvalExportMode.Evaluate));

        Assert.Contains("BeforeRef=2;AfterRef", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None)]
    [InlineData(DxpFieldEvalExportMode.Cache)]
    [InlineData(DxpFieldEvalExportMode.Evaluate)]
    public void UnsupportedDestinationNumeralStyleKeepsCachedLabel(DxpFieldEvalExportMode mode)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget ",
            simple: true, locked: false, forward: true, numbering: "decimalZero"), mode));

        Assert.Contains("BeforeRef=SavedPage;AfterRef", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None)]
    [InlineData(DxpFieldEvalExportMode.Cache)]
    [InlineData(DxpFieldEvalExportMode.Evaluate)]
    public void ResolvesEmptyBookmarks(DxpFieldEvalExportMode mode)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget ",
            simple: true, locked: false, forward: true, emptyTarget: true), mode));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("BeforeRef=2;AfterRef", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None, "header")]
    [InlineData(DxpFieldEvalExportMode.Cache, "header")]
    [InlineData(DxpFieldEvalExportMode.Evaluate, "header")]
    [InlineData(DxpFieldEvalExportMode.None, "footer")]
    [InlineData(DxpFieldEvalExportMode.Cache, "footer")]
    [InlineData(DxpFieldEvalExportMode.Evaluate, "footer")]
    public void RepeatedStoriesUseTheBodyTargetPage(DxpFieldEvalExportMode mode, string story)
    {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(Create(" PAGEREF _RefTarget ",
            simple: false, locked: false, forward: true, story: story), mode));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.All(pdf.GetPages(), page => Assert.Contains("BeforeRef=2;AfterRef", page.Text));
    }

    [Theory]
    [InlineData(DxpFieldEvalExportMode.None)]
    [InlineData(DxpFieldEvalExportMode.Cache)]
    [InlineData(DxpFieldEvalExportMode.Evaluate)]
    public void SharedProbeRefreshesOnlyAbsoluteUnlockedPageLabels(DxpFieldEvalExportMode mode)
    {
        var path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
            "../../../..", "fixtures", "docx", "probes", "shared-reference-field-hyperlinks.docx"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Render(File.ReadAllBytes(path), mode));
        var text = pdf.GetPage(1).Text;

        Assert.DoesNotContain("99", text);
        Assert.Contains("77", text);
        Assert.Contains("HiddenCached", text);
        Assert.Contains("onpage2", string.Concat(text.Where(character => !char.IsWhiteSpace(character))));
    }

    private static string FontFace(string? name) =>
        name != null && name.Length > 7 && name[6] == '+' ? name[7..] : name ?? string.Empty;

    private static byte[] Render(byte[] source, DxpFieldEvalExportMode mode)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        return DxpExport.ExportToBytes(source, new DxpFlowPdfVisitor(),
            new DxpExportOptions { FieldEvalMode = mode });
    }

    private static byte[] Create(string instruction, bool simple, bool locked, bool forward,
        string? numbering = null, bool emptyTarget = false, string? story = null,
        string? targetVisibility = null)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
        {
            var main = document.AddMainDocumentPart();
            var reference = new Paragraph(new Run(new Text("BeforeRef=")));
            if (simple)
                reference.Append(new SimpleField(new Run(new Text("Saved")), new Run(new Text("Page")))
                    { Instruction = instruction, FieldLock = locked });
            else
                reference.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin, FieldLock = locked }),
                    new Run(new FieldCode(instruction[..4])), new Run(new FieldCode(instruction[4..])),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("Saved")), new Run(new Text("Page")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            reference.Append(new Run(new Text(";AfterRef")));
            var target = new Paragraph(new BookmarkStart { Id = "1", Name = "_RefTarget" },
                new Run(new Text("Target")), new BookmarkEnd { Id = "1" });
            if (emptyTarget)
                target.GetFirstChild<Run>()!.Remove();
            var finalProperties = new SectionProperties();
            if (numbering != null)
            {
                reference.PrependChild(new ParagraphProperties(new SectionProperties(
                    new SectionType { Val = SectionMarkValues.NextPage })));
                var pageNumbers = new PageNumberType { Start = 7 };
                pageNumbers.SetAttribute(new OpenXmlAttribute("w", "fmt",
                    "http://schemas.openxmlformats.org/wordprocessingml/2006/main", numbering));
                finalProperties.Append(new SectionType { Val = SectionMarkValues.NextPage }, pageNumbers);
            }
            else
                (forward ? target : reference).PrependChild(new ParagraphProperties(new PageBreakBefore()));
            OpenXmlElement targetBlock = target;
            if (targetVisibility != null)
            {
                var properties = target.ParagraphProperties ?? target.PrependChild(new ParagraphProperties());
                if (targetVisibility is "hiddenMark" or "visibleHiddenMark")
                    properties.Append(new ParagraphMarkRunProperties(new Vanish
                        { Val = targetVisibility == "hiddenMark" }));
                if (targetVisibility is "deletedEmptyMark" or "visibleDeletedMark")
                    properties.Append(new ParagraphMarkRunProperties(new Deleted { Id = "1", Author = "Fixture" }));
                if (targetVisibility == "numberedEmptySection")
                    properties.Append(new NumberingProperties(new NumberingId { Val = 0 }),
                        new SectionProperties());
                if (targetVisibility is "deletedEmptyMark" or "numberedEmptySection" or "trailingNestedTable")
                    target.GetFirstChild<Run>()!.Remove();
                if (targetVisibility == "trailingNestedTable")
                {
                    target.ParagraphProperties = null;
                    targetBlock = new Table(new TableRow(new TableCell(
                        new Table(new TableRow(new TableCell(new Paragraph(new Run(new Text("Nested table")))))),
                        target)));
                }
                foreach (var text in reference.Descendants<Text>().Where(text => text.Text is "Saved" or "Page"))
                    text.Parent!.PrependChild(new RunProperties(text.Text == "Saved" ? new Bold() : new Italic()));
            }
            var bodyReference = story == null ? reference : new Paragraph(new Run(new Text("Reference story body")));
            main.Document = new Document(new Body(forward ? bodyReference : targetBlock,
                forward ? targetBlock : bodyReference, finalProperties));
            if (story == "header")
            {
                var header = main.AddNewPart<HeaderPart>();
                header.Header = new Header(reference);
                finalProperties.PrependChild(new HeaderReference
                    { Id = main.GetIdOfPart(header), Type = HeaderFooterValues.Default });
            }
            if (story == "footer")
            {
                var footer = main.AddNewPart<FooterPart>();
                footer.Footer = new Footer(reference);
                finalProperties.PrependChild(new FooterReference
                    { Id = main.GetIdOfPart(footer), Type = HeaderFooterValues.Default });
            }
        }
        return stream.ToArray();
    }
}

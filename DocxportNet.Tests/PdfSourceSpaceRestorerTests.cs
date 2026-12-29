using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Visitors.Pdf;
using PdfSharp.Drawing;
using PdfSharp.Fonts;
using PdfSharp.Pdf;

namespace DocxportNet.Tests;

public sealed class PdfSourceSpaceRestorerTests
{
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(4)]
    public void RestoresExactInterwordSpaceCounts(int spaces)
    {
        string[] words = ["Alpha", "Bravo", "Charlie", "Delta"];
        var content = Commands(words);
        var source = string.Join(new string(' ', spaces), words);

        Assert.True(DxpPdfSourceSpaceRestorer.TryRestore(content, source, words[0], 0,
            out var revised, out var count, out var cursor));

        Assert.Equal(3 * spaces, count);
        Assert.Equal(source.Length, cursor);
        Assert.Equal(3, Regex.Matches(revised, @"\( \) Tj").Count);
        Assert.Equal(spaces == 1 ? 0 : 3, Regex.Matches(revised, "/ActualText").Count);
        if (spaces > 1)
            Assert.Contains("/ActualText (" + new string(' ', spaces) + ")", revised);
    }

    [Theory]
    [InlineData("\t")]
    [InlineData("\r")]
    [InlineData("\n")]
    [InlineData("\u00a0")]
    [InlineData("\u202f")]
    public void DoesNotConvertOtherSeparatorsToOrdinarySpaces(string separator)
    {
        string[] words = ["Alpha", "Bravo", "Charlie", "Delta"];
        var content = Commands(words);

        Assert.False(DxpPdfSourceSpaceRestorer.TryRestore(content, string.Join(separator, words),
            words[0], 0, out var revised, out var count, out var cursor));

        Assert.Equal(content, revised);
        Assert.Equal(0, count);
        Assert.Equal(0, cursor);
    }

    [Theory]
    [InlineData("\t")]
    [InlineData("\u00a0")]
    public void DoesNotSkipOtherSeparatorsBeforeTheAnchor(string separator)
    {
        string[] words = ["Alpha", "Bravo", "Charlie", "Delta"];
        var content = Commands(words);

        Assert.False(DxpPdfSourceSpaceRestorer.TryRestore(content,
            separator + string.Join(" ", words), words[0], 0, out var revised, out var count, out _));

        Assert.Equal(content, revised);
        Assert.Equal(0, count);
    }

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    public void RetainsAllSpacesAroundARaisedFootnoteMarker(int spaces)
    {
        string[] prefix = ["Alpha", "Bravo", "Charlie", "Delta"];
        var content = Commands(prefix) + "\n/F1 8 Tf\n1 4 Td\n(9) Tj\n/F1 12 Tf\n1 -4 Td\n" +
            Commands(["Echo", "Foxtrot"]);
        var source = string.Join(" ", prefix) + new string(' ', spaces) + "Echo Foxtrot";

        Assert.True(DxpPdfSourceSpaceRestorer.TryRestore(content, source, "Alpha", 0,
            out var revised, out var count, out var cursor));

        Assert.Equal(4 + spaces, count);
        Assert.Equal(source.Length, cursor);
        Assert.Contains("(Delta) Tj\n( ) Tj\n/F1 8 Tf", revised);
        if (spaces > 2)
            Assert.Contains("(9) Tj\n/Span <</ActualText (" + new string(' ', spaces - 1) + ")", revised);
        else
            Assert.Contains("(9) Tj\n( ) Tj", revised);
    }

    [Theory]
    [InlineData("\t")]
    [InlineData("\n")]
    [InlineData("\u00a0")]
    public void DoesNotConsumeOtherTrailingSeparators(string separator)
    {
        string[] words = ["Alpha", "Bravo", "Charlie", "Delta"];
        var source = string.Join(" ", words) + separator;

        Assert.True(DxpPdfSourceSpaceRestorer.TryRestore(Commands(words), source, words[0], 0,
            out _, out _, out var cursor));

        Assert.Equal(source.Length - separator.Length, cursor);
    }

    [Theory]
    [InlineData(false, 3)]
    [InlineData(true, 5)]
    public void XmlSpaceControlsExtractedSpacesWithoutMovingGlyphs(bool preserveFirstRun, int firstGap)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        string[] words = ["SourceAlpha", "SourceBravo", "SourceCharlie", "SourceDelta",
            "SourceEcho", "SourceFoxtrot", "SourceGolf", "SourceHotel"];
        using var sourceStream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(sourceStream, WordprocessingDocumentType.Document, true))
        {
            var main = package.AddMainDocumentPart();
            var first = new Text("  " + words[0] + "  ");
            if (preserveFirstRun)
                first.Space = SpaceProcessingModeValues.Preserve;
            main.Document = new Document(new Body(new Paragraph(new Run(first),
                new Run(new Text("   " + string.Join(" ", words.Skip(1)))
                    { Space = SpaceProcessingModeValues.Preserve }))));
        }
        using var source = WordprocessingDocument.Open(new MemoryStream(sourceStream.ToArray()), false);
        using var baseline = CreatePdf(words);
        using var modified = CreatePdf(words);

        Assert.Equal(firstGap + 6, DxpPdfSourceSpaceRestorer.Restore(modified, source));

        var baselineBytes = Save(baseline);
        var modifiedBytes = Save(modified);
        using var extracted = UglyToad.PdfPig.PdfDocument.Open(modifiedBytes,
            new UglyToad.PdfPig.ParsingOptions { UseActualText = true });
        Assert.Equal(words[0] + new string(' ', firstGap) + string.Join(" ", words.Skip(1)),
            extracted.GetPage(1).Text);
        using var before = UglyToad.PdfPig.PdfDocument.Open(baselineBytes);
        using var after = UglyToad.PdfPig.PdfDocument.Open(modifiedBytes);
        Assert.Equal(before.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
                .Select(letter => (letter.Value, letter.StartBaseLine, letter.GlyphRectangle)),
            after.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
                .Select(letter => (letter.Value, letter.StartBaseLine, letter.GlyphRectangle)));
    }

    [Fact]
    public void AmbiguousAnchorsLeaveContentUntouched()
    {
        string[] words = ["Alpha", "Bravo", "Charlie", "Delta"];
        var content = Commands(words) + "\n" + Commands(words);

        Assert.False(DxpPdfSourceSpaceRestorer.TryRestore(content, string.Join("  ", words),
            words[0], 0, out var revised, out var count, out _));

        Assert.Equal(content, revised);
        Assert.Equal(0, count);
    }

    private static string Commands(string[] words) =>
        string.Join("\n20 0 Td\n", words.Select(word => "(" + word + ") Tj"));

    private static PdfDocument CreatePdf(string[] words)
    {
        var document = new PdfDocument();
        var page = document.AddPage();
        using var graphics = XGraphics.FromPdfPage(page);
        var font = new XFont("Arial", 8, XFontStyleEx.Regular,
            new XPdfFontOptions(PdfFontEncoding.WinAnsi));
        for (var index = 0; index < words.Length; index++)
            graphics.DrawString(words[index], font, XBrushes.Black, 30 + index * 65, 100);
        return document;
    }

    private static byte[] Save(PdfDocument document)
    {
        using var output = new MemoryStream();
        document.Save(output, closeStream: false);
        return output.ToArray();
    }
}

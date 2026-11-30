using System.IO.Compression;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Wasm;

namespace DocxportNet.Tests;

public sealed class GoBackBookmarkSimplificationTests
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Fact]
    public void RemovalIsOptInAndEnablesMergingWithoutRemovingOrdinaryBookmarks()
    {
        var input = Create(new Paragraph(new Run(new Text("A")), Start("0"), new Run(new Text("B")), End("0"),
            new Run(new Text("C")), Start("1", "Keep"), new Run(new Text("D")), End("1")));
        var original = input.ToArray();
        Assert.Equal(input, DxpDocxSimplifier.Simplify(input).DocumentBytes);
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveGoBackBookmark = true });
        Assert.Equal(1, result.Report.GoBackBookmarksRemoved);
        Assert.Equal(1, result.Report.PartsChanged);
        Assert.Equal(2, result.Report.RunsMerged);
        using var doc = Open(result.DocumentBytes);
        var body = doc.MainDocumentPart!.Document.Body!;
        Assert.Equal("ABCD", body.InnerText);
        Assert.Equal("ABC", body.Descendants<Run>().First().InnerText);
        Assert.Equal("Keep", Assert.Single(body.Descendants<BookmarkStart>()).Name!.Value);
        Assert.Equal("1", Assert.Single(body.Descendants<BookmarkEnd>()).Id!.Value);
        Assert.Empty(new OpenXmlValidator().Validate(doc));
        Assert.Equal(original, input);
        var twice = DxpDocxSimplifier.Simplify(result.DocumentBytes, new() { RemoveGoBackBookmark = true });
        Assert.Equal(result.DocumentBytes, twice.DocumentBytes);
        Assert.Equal(0, twice.Report.GoBackBookmarksRemoved);
        Assert.Equal(0, twice.Report.PartsChanged);
        Assert.Equal(Entry(input, "word/styles.xml"), Entry(result.DocumentBytes, "word/styles.xml"));
    }

    [Fact]
    public void RangesCanSpanParagraphsAndIdsAreScopedToEachPart()
    {
        var input = Create(new Paragraph(Start("0"), new Run(new Text("A"))),
            new Paragraph(new Run(new Text("B")), End("0")));
        using var stream = new MemoryStream();
        stream.Write(input, 0, input.Length);
        stream.Position = 0;
        using (var doc = WordprocessingDocument.Open(stream, true))
            doc.MainDocumentPart!.AddNewPart<HeaderPart>().Header = new Header(new Paragraph(Start("0", "KeepHeader"), new Run(new Text("Header")), End("0")));
        input = stream.ToArray();
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveGoBackBookmark = true, MergeEquivalentRuns = false, ConsolidateTextNodes = false });
        Assert.Equal(1, result.Report.GoBackBookmarksRemoved);
        Assert.Equal(1, result.Report.PartsChanged);
        using var output = Open(result.DocumentBytes);
        Assert.Empty(output.MainDocumentPart!.Document.Descendants<BookmarkStart>());
        Assert.Empty(output.MainDocumentPart.Document.Descendants<BookmarkEnd>());
        Assert.Equal("AB", output.MainDocumentPart.Document.InnerText);
        Assert.Equal("KeepHeader", Assert.Single(output.MainDocumentPart.HeaderParts.Single().Header!.Descendants<BookmarkStart>()).Name!.Value);
        Assert.Equal(Entry(input, "word/header1.xml"), Entry(result.DocumentBytes, "word/header1.xml"));
    }

    [Theory]
    [InlineData("<w:bookmarkStart w:id='0' w:name='_GoBack'/>")]
    [InlineData("<w:bookmarkEnd w:id='0'/>")]
    [InlineData("<w:bookmarkStart w:id='0' w:name='_GoBack'/><w:bookmarkStart w:id='00' w:name='Keep'/><w:bookmarkEnd w:id='0'/>")]
    [InlineData("<w:bookmarkStart w:id='0' w:name='_GoBack'/><w:bookmarkEnd w:id='0'/><w:bookmarkEnd w:id='00'/>")]
    [InlineData("<w:bookmarkEnd w:id='0'/><w:bookmarkStart w:id='0' w:name='_GoBack'/>")]
    [InlineData("<w:bookmarkStart w:id='-1' w:name='_GoBack'/><w:bookmarkEnd w:id='-1'/>")]
    [InlineData("<w:bookmarkStart w:name='_GoBack'/><w:bookmarkEnd w:id='0'/>")]
    [InlineData("<w:bookmarkStart w:id='invalid' w:name='_GoBack'/><w:bookmarkEnd w:id='invalid'/>")]
    [InlineData("<w:bookmarkStart w:id='0' w:name='_goback'/><w:bookmarkEnd w:id='0'/>")]
    [InlineData("<w:bookmarkStart w:id='0' w:name='_GoBackExtra'/><w:bookmarkEnd w:id='0'/>")]
    public void LeavesIncompleteAmbiguousAndOtherBookmarksUntouched(string markup)
    {
        var input = Create(new Paragraph($"<w:p xmlns:w='{W}'>{markup}<w:r><w:t>Text</w:t></w:r></w:p>"));
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveGoBackBookmark = true });
        Assert.Equal(input, result.DocumentBytes);
        Assert.Equal(0, result.Report.GoBackBookmarksRemoved);
        Assert.Equal(0, result.Report.PartsChanged);
    }

    [Fact]
    public void RemovesMultiplePairsAndMatchesEquivalentNumericIds()
    {
        var input = Create(new Paragraph(Start("01"), new Run(new Text("A")), End("1"),
            Start("2"), new Run(new Text("B")), End("2")));
        var result = DxpDocxSimplifier.Simplify(input, new() { RemoveGoBackBookmark = true });
        Assert.Equal(2, result.Report.GoBackBookmarksRemoved);
        using var output = Open(result.DocumentBytes);
        Assert.Empty(output.MainDocumentPart!.Document.Descendants<BookmarkStart>());
        Assert.Empty(output.MainDocumentPart.Document.Descendants<BookmarkEnd>());
        Assert.Equal("AB", output.MainDocumentPart.Document.InnerText);
    }

    [Fact]
    public void ExportAndBrowserJsonHonorTheOption()
    {
        var input = Create(new Paragraph(Start("0"), new Run(new Text("A")), End("0")));
        var exported = DxpDocxExport.Export(input, new() {
            FieldEvalMode = DxpFieldEvalExportMode.None, DocxSimplification = new() { RemoveGoBackBookmark = true }
        });
        using var doc = Open(exported);
        Assert.Empty(doc.MainDocumentPart!.Document.Descendants<BookmarkStart>());
        Assert.Empty(doc.MainDocumentPart.Document.Descendants<BookmarkEnd>());
        Assert.Equal("A", doc.MainDocumentPart.Document.InnerText);
        using var json = JsonDocument.Parse(BrowserExports.SimplifyDocxForTests(input, "{\"removeGoBackBookmark\":true}"));
        Assert.Equal(1, json.RootElement.GetProperty("report").GetProperty("goBackBookmarksRemoved").GetInt32());
        using var browserDoc = Open(Convert.FromBase64String(json.RootElement.GetProperty("documentBytes").GetString()!));
        Assert.Empty(browserDoc.MainDocumentPart!.Document.Descendants<BookmarkStart>());
        Assert.Empty(browserDoc.MainDocumentPart.Document.Descendants<BookmarkEnd>());
    }

    private static BookmarkStart Start(string id, string name = "_GoBack") => new() { Id = id, Name = name };
    private static BookmarkEnd End(string id) => new() { Id = id };
    private static WordprocessingDocument Open(byte[] bytes) => WordprocessingDocument.Open(new MemoryStream(bytes), false);
    private static byte[] Entry(byte[] bytes, string path)
    {
        using var zip = new ZipArchive(new MemoryStream(bytes));
        using var source = zip.GetEntry(path)!.Open();
        using var target = new MemoryStream();
        source.CopyTo(target);
        return target.ToArray();
    }
    private static byte[] Create(params OpenXmlElement[] paragraphs)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(paragraphs));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();
        }
        return stream.ToArray();
    }
}

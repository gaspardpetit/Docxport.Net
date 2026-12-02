using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Markdown;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerSplitColorTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return root!.FullName;
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "fixtures/docx/regressions/list-markers/HtmlMarkerSplitColor/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("rejectedCssColor").GetString(), row.GetProperty("acceptedCssColor").GetString()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void PaintsEachSplitMarkerWithItsOwnHistoryView(string source, string? rejected, string? accepted)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), source), false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        var main = document.MainDocumentPart!;
        string[] Snapshot() => [main.Document.OuterXml, main.StyleDefinitionsPart!.Styles!.OuterXml, main.NumberingDefinitionsPart!.Numbering!.OuterXml];
        var before = Snapshot();
        foreach (var (config, color) in new[] {
            (DxpHtmlVisitorConfig.CreateRichConfig(), true), (DxpHtmlVisitorConfig.CreatePlainConfig(), false),
            (DxpHtmlVisitorConfig.CreateRichConfig() with { EmitRunColor = false }, false),
            (DxpHtmlVisitorConfig.CreatePlainConfig() with { EmitRunColor = true }, true) })
            AssertColors(document, color ? rejected : null, color ? accepted : null, config);
        Assert.Equal(before, Snapshot());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DifferentNumberingIdentitiesRetainExistingSplitPaint(bool differentText)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), "fixtures/docx/regressions/list-markers/HtmlMarkerStyleColorHistory/source/style-to-style.docx"), false);
        var main = document.MainDocumentPart!;
        var numbering = main.NumberingDefinitionsPart!.Numbering!;
        var instance = (NumberingInstance)numbering.Elements<NumberingInstance>().First().CloneNode(true);
        instance.NumberID = 2;
        if (differentText)
        {
            var abstractNum = (AbstractNum)numbering.Elements<AbstractNum>().First().CloneNode(true);
            abstractNum.AbstractNumberId = 2;
            abstractNum.Elements<Level>().First().LevelText!.Val = "z%1q";
            numbering.InsertBefore(abstractNum, numbering.Elements<NumberingInstance>().First());
            instance.AbstractNumId!.Val = 2;
        }
        numbering.Append(instance);
        foreach (var change in main.Document.Descendants<ParagraphPropertiesChange>())
            change.ParagraphPropertiesExtended!.NumberingProperties!.NumberingId!.Val = 2;
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        // Numbering changes require their own per-view marker import. This PR
        // must preserve their existing split representation and paint.
        AssertColors(document, null, null);
    }

    internal static void AssertColors(WordprocessingDocument document, string? rejected, string? accepted, DxpHtmlVisitorConfig? config = null)
    {
        config ??= DxpHtmlVisitorConfig.CreateRichConfig();
        config.TrackedChangeMode = DxpTrackedChangeMode.SplitChanges;
        var html = new HtmlParser().ParseDocument(DxpExport.ExportToString(document, new DxpHtmlVisitor(config)));
        void Check(IElement marker, string? expected)
        {
            var declaration = (marker.GetAttribute("style") ?? "").Split(';').FirstOrDefault(p => p.StartsWith("color:", StringComparison.Ordinal));
            Assert.Equal(expected == null ? null : "color:" + expected, declaration);
            Assert.All(marker.QuerySelectorAll("span"), child => Assert.DoesNotContain((child.GetAttribute("style") ?? "").Split(';'), p => p.StartsWith("color:", StringComparison.Ordinal)));
        }
        var splits = html.QuerySelectorAll(".dxp-split");
        if (rejected == accepted)
        {
            Assert.Empty(splits);
            var markers = html.QuerySelectorAll(".dxp-marker");
            Assert.Equal(new[] { "a1b", "a2b", "a3b" }, markers.Select(m => m.TextContent.Trim()));
            Assert.All(markers, marker => Check(marker, accepted));
        }
        else
        {
            Assert.Equal(3, splits.Length);
            for (var i = 0; i < splits.Length; i++)
            {
                var columns = splits[i].Children.Where(c => c.ClassList.Contains("dxp-split-column")).ToArray();
                Assert.Equal(2, columns.Length);
                foreach (var (column, expected) in new[] { (columns[0], rejected), (columns[1], accepted) })
                {
                    var marker = Assert.Single(column.QuerySelectorAll(".dxp-marker"));
                    Assert.Equal("a" + (i + 1) + "b", marker.TextContent.Trim());
                    Check(marker, expected);
                }
            }
        }
    }
}

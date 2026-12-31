using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerOrdinaryCycleImportColorTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return root!.FullName;
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerOrdinaryCycleImportColor/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString(),
                row.GetProperty("cycleStyleIds").EnumerateArray().Select(v => v.GetString()!).ToArray(),
                row.GetProperty("definitionOrder").EnumerateArray().Select(v => v.GetString()!).ToArray(), row.GetProperty("cutSource").GetString()!];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void ResolvesMarkerColorFromWordsRepairedOrdinaryCycle(string source, string? expected, string[] cycleIds, string[] order, string cutSource)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), source), false);
        using (var validation = WordprocessingDocument.Open(Path.Combine(Root(), source), false, new OpenSettings {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013) }))
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(validation));
        var main = document.MainDocumentPart!;
        Assert.Equal(order, main.StyleDefinitionsPart!.Styles!.Elements<Style>()
            .Where(style => cycleIds.Contains(style.StyleId?.Value)).Select(style => style.StyleId!.Value!));
        var definitions = main.StyleDefinitionsPart.Styles.Elements<Style>().ToArray();
        foreach (var id in cycleIds)
        {
            var style = Assert.Single(definitions.Where(style => style.StyleId?.Value == id));
            Assert.Contains(style.BasedOn!.Val!.Value!, cycleIds);
            Assert.False(style.Default?.Value ?? false);
            Assert.NotEqual("Normal", style.StyleName?.Val?.Value);
        }
        // This metadata is also checked against Word's imported BaseStyle graph.
        var cut = Assert.Single(definitions.Where(style => style.StyleId?.Value == cutSource));
        Assert.True(Array.IndexOf(order, cutSource) < Array.IndexOf(order, cut.BasedOn!.Val!.Value!));
        string[] Snapshot() => [main.Document!.OuterXml, main.StyleDefinitionsPart.Styles.OuterXml,
            main.NumberingDefinitionsPart!.Numbering!.OuterXml, main.ThemePart?.Theme?.OuterXml ?? ""];
        var before = Snapshot();
        foreach (var (config, color) in new[] {
            (DxpHtmlVisitorConfig.CreateRichConfig(), true), (DxpHtmlVisitorConfig.CreatePlainConfig(), false),
            (DxpHtmlVisitorConfig.CreateRichConfig() with { EmitRunColor = false }, false),
            (DxpHtmlVisitorConfig.CreatePlainConfig() with { EmitRunColor = true }, true) })
        {
            var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document, new DxpHtmlVisitor(config)))
                .QuerySelectorAll(".dxp-marker");
            Assert.Equal(new[] { "a1b", "a2b", "a3b" }, markers.Select(m => m.TextContent.Trim()));
            foreach (var marker in markers)
            {
                var css = (marker.GetAttribute("style") ?? "").Split(';');
                Assert.Equal(color && expected != null ? "color:" + expected : null,
                    css.FirstOrDefault(p => p.StartsWith("color:", StringComparison.Ordinal)));
                Assert.Equal(color ? "text-decoration-color:#FF0000" : null,
                    css.FirstOrDefault(p => p.StartsWith("text-decoration-color:", StringComparison.Ordinal)));
                Assert.All(marker.QuerySelectorAll("span"), child =>
                    Assert.DoesNotContain((child.GetAttribute("style") ?? "").Split(';'),
                        p => p.StartsWith("color:", StringComparison.Ordinal)));
            }
        }
        Assert.Equal(before, Snapshot());
    }

    [Theory]
    [InlineData("Loop1")]
    [InlineData("loop1")]
    [InlineData("LOOP1")]
    public void CharacterIdCollisionsRetainThePreviousImportPath(string id)
    {
        using var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerOrdinaryCycleImportColor/source/order-210-outside.docx")));
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, true);
        document.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(new Style(
            new StyleName { Val = "Collision" }, new StyleRunProperties(new Color { Val = "FF0000" })) {
                Type = StyleValues.Character, StyleId = id });
        var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.DoesNotContain((marker.GetAttribute("style") ?? "").Split(';'),
            property => property.StartsWith("color:", StringComparison.Ordinal)));
    }
}

using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Markdown;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerStyleColorHistoryTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return Path.Combine(root!.FullName, "fixtures/docx/regressions/list-markers/HtmlMarkerStyleColorHistory");
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "word-evidence.json")));
        using var inlineJson = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "inline-word-evidence.json")));
        var inlineColors = inlineJson.RootElement.GetProperty("cases").EnumerateArray()
            .ToDictionary(row => row.GetProperty("case").GetString()!, row => row.GetProperty("expectedCssColor").GetString());
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            foreach (var mode in new[] { DxpTrackedChangeMode.AcceptChanges, DxpTrackedChangeMode.RejectChanges, DxpTrackedChangeMode.SplitChanges, DxpTrackedChangeMode.InlineChanges })
                yield return [row.GetProperty("case").GetString()!, mode, mode == DxpTrackedChangeMode.InlineChanges ? inlineColors[row.GetProperty("case").GetString()!] : row.GetProperty(mode == DxpTrackedChangeMode.AcceptChanges ? "acceptedCssColor" : mode == DxpTrackedChangeMode.RejectChanges ? "rejectedCssColor" : "splitCssColor").GetString()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void SelectsStyleColorForTheRequestedHistoryView(string name, DxpTrackedChangeMode mode, string? expected)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), "source", name + ".docx"), false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        var main = document.MainDocumentPart!;
        string[] Snapshot() => [main.Document.OuterXml, main.StyleDefinitionsPart!.Styles!.OuterXml, main.NumberingDefinitionsPart!.Numbering!.OuterXml];
        var before = Snapshot();
        foreach (var (config, color) in new[] {
            (DxpHtmlVisitorConfig.CreateRichConfig(), true), (DxpHtmlVisitorConfig.CreatePlainConfig(), false),
            (DxpHtmlVisitorConfig.CreateRichConfig() with { EmitRunColor = false }, false),
            (DxpHtmlVisitorConfig.CreatePlainConfig() with { EmitRunColor = true }, true) })
        {
            config.TrackedChangeMode = mode;
            var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document, new DxpHtmlVisitor(config))).QuerySelectorAll(".dxp-marker");
            Assert.Equal(new[] { "a1b", "a2b", "a3b" }, markers.Select(m => m.TextContent.Trim()));
            Assert.All(markers, marker => {
                var declaration = (marker.GetAttribute("style") ?? "").Split(';').FirstOrDefault(p => p.StartsWith("color:", StringComparison.Ordinal));
                Assert.Equal(color && expected != null ? "color:" + expected : null, declaration);
                Assert.All(marker.QuerySelectorAll("span"), child => Assert.DoesNotContain((child.GetAttribute("style") ?? "").Split(';'), p => p.StartsWith("color:", StringComparison.Ordinal)));
            });
        }
        Assert.Equal(before, Snapshot());
    }
}

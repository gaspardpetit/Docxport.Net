using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerAchromaticThemeModifiersTests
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
            "fixtures/docx/regressions/list-markers/HtmlMarkerAchromaticThemeModifiers/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("path").GetString()!,
                row.GetProperty("expectedCssColor").GetString()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void ResolvesNeutralMarkerModifiersWithoutChangingOtherColorPolicies(string source, string path, string? expected)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), source), false);
        using (var validation = WordprocessingDocument.Open(Path.Combine(Root(), source), false, new OpenSettings {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013) }))
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(validation));
        var main = document.MainDocumentPart!;
        string[] Snapshot() => [main.Document.OuterXml, main.StyleDefinitionsPart!.Styles!.OuterXml,
            main.NumberingDefinitionsPart!.Numbering!.OuterXml, main.ThemePart!.Theme!.OuterXml,
            main.DocumentSettingsPart?.Settings?.OuterXml ?? ""];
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
                Assert.Equal(color && path == "glyph" && expected != null ? "color:" + expected : null,
                    css.FirstOrDefault(p => p.StartsWith("color:", StringComparison.Ordinal)));
                var underline = path == "glyph" ? "#FF0000" : expected;
                Assert.Equal(color && underline != null ? "text-decoration-color:" + underline : null,
                    css.FirstOrDefault(p => p.StartsWith("text-decoration-color:", StringComparison.Ordinal)));
                Assert.All(marker.QuerySelectorAll("span"), child =>
                    Assert.DoesNotContain((child.GetAttribute("style") ?? "").Split(';'),
                        p => p.StartsWith("color:", StringComparison.Ordinal)));
            }
        }
        Assert.Equal(before, Snapshot());
    }

    [Theory]
    [InlineData("")]
    [InlineData("0")]
    [InlineData("0000")]
    [InlineData("GG")]
    [InlineData(" 0")]
    [InlineData("0 ")]
    public void MalformedIntermediateModifiersRetainTheUnsupportedPath(string amount)
    {
        foreach (var path in new[] { "glyph", "underline" })
        {
            using var stream = new MemoryStream();
            stream.Write(File.ReadAllBytes(Path.Combine(Root(),
                $"fixtures/docx/regressions/list-markers/HtmlMarkerAchromaticThemeModifiers/source/{path}-808080-tint-80.docx")));
            stream.Position = 0;
            using var document = WordprocessingDocument.Open(stream, true);
            var properties = document.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!
                .Descendants<NumberingSymbolRunProperties>().Single();
            var color = properties.ChildElements.Single(node => node.LocalName == (path == "glyph" ? "color" : "u"));
            // Deliberately malformed XML is a preservation guard, not a Word-supported fixture.
            color.SetAttribute(new OpenXmlAttribute("w", "themeTint",
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main", amount));
            var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
                new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
            Assert.Equal(3, markers.Length);
            var prefix = path == "glyph" ? "color:" : "text-decoration-color:";
            Assert.All(markers, marker => Assert.DoesNotContain((marker.GetAttribute("style") ?? "").Split(';'),
                property => property.StartsWith(prefix, StringComparison.Ordinal)));
        }
    }
}

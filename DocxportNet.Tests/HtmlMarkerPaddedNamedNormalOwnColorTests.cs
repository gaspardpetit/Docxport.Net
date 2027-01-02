using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerPaddedNamedNormalOwnColorTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return root!.FullName;
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "fixtures/docx/regressions/list-markers/HtmlMarkerPaddedNamedNormalOwnColor/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void RetainsOwnRgbWithAsciiSpacePaddedNamedId(string source, string? expected)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), source), false);
        using (var validation = WordprocessingDocument.Open(Path.Combine(Root(), source), false, new OpenSettings {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013) }))
        {
            var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(validation).ToArray();
            Assert.Empty(errors);
        }
        var main = document.MainDocumentPart!;
        string[] Snapshot() => [main.Document.OuterXml, main.StyleDefinitionsPart!.Styles!.OuterXml,
            main.NumberingDefinitionsPart!.Numbering!.OuterXml, main.ThemePart?.Theme?.OuterXml ?? ""];
        var before = Snapshot();
        foreach (var (config, color) in new[] {
            (DxpHtmlVisitorConfig.CreateRichConfig(), true), (DxpHtmlVisitorConfig.CreatePlainConfig(), false),
            (DxpHtmlVisitorConfig.CreateRichConfig() with { EmitRunColor = false }, false),
            (DxpHtmlVisitorConfig.CreatePlainConfig() with { EmitRunColor = true }, true) })
        {
            var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document, new DxpHtmlVisitor(config))).QuerySelectorAll(".dxp-marker");
            Assert.Equal(new[] { "a1b", "a2b", "a3b" }, markers.Select(m => m.TextContent.Trim()));
            Assert.All(markers, marker => {
                var declaration = (marker.GetAttribute("style") ?? "").Split(';').FirstOrDefault(p => p.StartsWith("color:", StringComparison.Ordinal));
                Assert.Equal(color && expected != null ? "color:" + expected : null, declaration);
                Assert.Equal(color ? "text-decoration-color:#FF0000" : null, (marker.GetAttribute("style") ?? "").Split(';').FirstOrDefault(p => p.StartsWith("text-decoration-color:", StringComparison.Ordinal)));
                Assert.All(marker.QuerySelectorAll("span"), child => Assert.DoesNotContain((child.GetAttribute("style") ?? "").Split(';'), p => p.StartsWith("color:", StringComparison.Ordinal)));
            });
        }
        Assert.Equal(before, Snapshot());
    }

    [Theory]
    [InlineData(" Normal ")]
    [InlineData("\tNormal\t")]
    public void PaddedParagraphNormalRetainsExistingFallback(string name)
        => AssertRetained(styles => styles.Elements<Style>().Single(s => s.StyleName?.Val?.Value == "Normal").StyleName!.Val = name);

    [Theory]
    [InlineData("")]
    public void InvalidParagraphIdsRetainExistingFallback(string id)
        => AssertRetained(styles => styles.Elements<Style>().Single(s => s.StyleName?.Val?.Value == "Normal").StyleId = id);

    [Theory]
    [InlineData("Normal")]
    [InlineData("normal")]
    public void AmbiguousReservedIdsRetainExistingFallback(string id)
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = id }));

    [Fact]
    public void UnknownDefaultFlagsRetainExistingFallback()
    {
        AssertRetained(styles => {
            var unrelated = new Style(new StyleName { Val = "Unrelated" }) {
                Type = StyleValues.Paragraph, StyleId = "Unrelated" };
            unrelated.SetAttribute(new OpenXmlAttribute("w", "default",
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "bogus"));
            styles.Append(unrelated);
        });
    }

    [Fact]
    public void UnresolvedDocumentThemeRetainsExistingFallback()
        => AssertRetained(styles => styles.Elements<Style>().Single(s => s.StyleName?.Val?.Value == "Normal")
            .StyleRunProperties!.Color!.ThemeColor = ThemeColorValues.Accent1);

    [Theory]
    [InlineData("\tNormalAlias\t")]
    [InlineData("\u00a0NormalAlias\u00a0")]
    public void NonAsciiSpacePaddingRetainsExistingFallback(string id)
        => AssertRetained(styles => styles.Elements<Style>().Single(s => s.StyleName?.Val?.Value == "Normal").StyleId = id);

    [Theory]
    [InlineData("NormalAlias")]
    [InlineData(" NORMALALIAS ")]
    public void TrimmedIdCollisionsRetainExistingFallback(string id)
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = id }));

    [Fact]
    public void InheritedOnlyColorRetainsExistingFallback()
        => AssertRetained(styles => styles.Elements<Style>().Single(s => s.StyleName?.Val?.Value == "Normal")
            .StyleRunProperties!.Color!.Remove());

    private static void AssertRetained(Action<Styles> mutate)
    {
        using var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerPaddedNamedNormalOwnColor/source/both-red.docx")));
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, true);
        mutate(document.MainDocumentPart!.StyleDefinitionsPart!.Styles!);
        var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.DoesNotContain((marker.GetAttribute("style") ?? "").Split(';'), p => p.StartsWith("color:", StringComparison.Ordinal)));
    }
}

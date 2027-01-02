using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerLaterMissingNormalFallbackTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return root!.FullName;
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "fixtures/docx/regressions/list-markers/HtmlMarkerLaterMissingNormalFallback/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void LaterMissingNormalUsesValidatedAncestry(string source, string? expected)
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


    [Fact]
    public void AnotherNormalNameRetainsExistingFallback()
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Normal" }) {
            Type = StyleValues.Paragraph, StyleId = "ThirdNormal" }));

    [Theory]
    [InlineData("NamedDuplicate")]
    [InlineData("namedduplicate")]
    public void UsableIdCollisionsRetainExistingFallback(string id)
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = id }));

    [Fact]
    public void ReservedIdRetainsExistingFallback()
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Reserved" }) {
            Type = StyleValues.Character, StyleId = "Normal" }));

    [Fact]
    public void PaddedUsableIdRetainsExistingFallback()
        => AssertRetained(styles => Usable(styles).StyleId = " NamedDuplicate ");

    [Fact]
    public void SpaceOnlyDefaultIdRetainsExistingFallback()
        => AssertRetained(styles => Missing(styles).StyleId = " ");

    [Fact]
    public void InheritedOnlyUsableColorRetainsExistingFallback()
        => AssertRetained(styles => Usable(styles).StyleRunProperties!.Color!.Remove());

    [Fact]
    public void DefaultOwnColorRetainsExistingPriority()
        => AssertRetained(styles => Missing(styles).StyleRunProperties =
            new StyleRunProperties(new Color { Val = "0000FF" }), "#0000FF");

    [Fact]
    public void UnknownDefaultFlagsRetainExistingFallback()
    {
        AssertRetained(styles => {
            var extra = new Style(new StyleName { Val = "Unrelated" }) { Type = StyleValues.Paragraph, StyleId = "Unrelated" };
            extra.SetAttribute(new OpenXmlAttribute("w", "default", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "bogus"));
            styles.Append(extra);
        });
    }

    [Fact]
    public void UnsupportedThemeRetainsExistingFallback()
        => AssertRetained(styles => Usable(styles).StyleRunProperties!.Color!.ThemeColor = ThemeColorValues.Accent1);

    [Fact]
    public void CompetingDefaultsRetainExistingFallback()
        => AssertRetained(styles => Usable(styles).Default = true, "#008000");

    [Fact]
    public void AnotherMissingIdRetainsExistingFallback()
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Unrelated" }) { Type = StyleValues.Character }));

    [Fact]
    public void UnsupportedAncestorThemeRetainsExistingFallback()
        => AssertRetained(styles => styles.Elements<Style>().Single(s => s.StyleId?.Value == "Ancestor1")
            .StyleRunProperties!.Color!.ThemeColor = ThemeColorValues.Accent1);

    [Fact]
    public void DanglingAncestorRetainsExistingFallback()
        => AssertRetained(styles => Missing(styles).BasedOn!.Val = "MissingAncestor");

    [Fact]
    public void PaddedAncestorReferenceRetainsExistingFallback()
        => AssertRetained(styles => Missing(styles).BasedOn!.Val = " Ancestor0 ");

    [Fact]
    public void AncestorIdCollisionRetainsExistingFallback()
        => AssertRetained(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = "Ancestor0" }));

    private static Style Usable(Styles styles) => styles.Elements<Style>().Single(s => s.StyleId?.Value == "NamedDuplicate");
    private static Style Missing(Styles styles) => styles.Elements<Style>().Single(s => string.IsNullOrEmpty(s.StyleId?.Value));

    private static void AssertRetained(Action<Styles> mutate, string? expected = null)
    {
        using var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerLaterMissingNormalFallback/source/ancestor-purple.docx")));
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, true);
        mutate(document.MainDocumentPart!.StyleDefinitionsPart!.Styles!);
        var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.Equal(expected == null ? null : "color:" + expected,
            (marker.GetAttribute("style") ?? "").Split(';').FirstOrDefault(p => p.StartsWith("color:", StringComparison.Ordinal))));
    }
}

using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerCharacterNormalCycleDefaultsTests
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
            "fixtures/docx/regressions/list-markers/HtmlMarkerCharacterNormalCycleDefaults/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString(),
                row.GetProperty("cycleStyleIds").EnumerateArray().Select(v => v.GetString()!).ToArray(),
                row.GetProperty("definitionOrder").EnumerateArray().Select(v => v.GetString()!).ToArray(),
                row.GetProperty("wordCompatibleStyleMark").GetBoolean()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void UsesDocumentDefaultsWhenOnlyACharacterStyleHasTheNormalId(string source, string? expected, string[] cycleIds, string[] order, bool wordCompatibleStyleMark)
    {
        using var document = WordprocessingDocument.Open(Path.Combine(Root(), source), false);
        using (var validation = WordprocessingDocument.Open(Path.Combine(Root(), source), false, new OpenSettings {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013) }))
            {
            var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(validation).ToArray();
            if (!wordCompatibleStyleMark) Assert.Empty(errors);
            else
            {
                Assert.NotEmpty(errors);
                Assert.All(errors, error => Assert.True(error.ErrorType == ValidationErrorType.Schema &&
                    error.Part?.Uri.ToString() == "/word/styles.xml" && error.Description.Contains("rPr", StringComparison.Ordinal) &&
                    ((error.Node?.LocalName == "pPr" && error.Node.Parent?.LocalName == "style") ||
                     (error.Node?.LocalName == "rPr" && error.Node.Parent?.LocalName == "pPr" && error.Node.Parent.Parent?.LocalName == "style")),
                    $"Unexpected schema exception: {error.Id}: {error.Description}"));
            }
        }
        var main = document.MainDocumentPart!;
        Assert.Equal(order, main.StyleDefinitionsPart!.Styles!.Elements<Style>()
            .Where(style => cycleIds.Contains(style.StyleId?.Value)).Select(style => style.StyleId!.Value!));
        var styles = main.StyleDefinitionsPart!.Styles!.Elements<Style>().ToArray();
        Assert.Empty(styles.Where(style => cycleIds.Contains(style.StyleId?.Value)).SelectMany(style => style.Descendants())
            .Where(node => node.LocalName == "color" && node.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        Assert.Empty(styles.Where(style => string.Equals(style.StyleName?.Val?.Value, "Normal", StringComparison.OrdinalIgnoreCase)));
        Assert.Equal(StyleValues.Character, Assert.Single(styles.Where(style =>
            string.Equals(style.StyleId?.Value, "Normal", StringComparison.OrdinalIgnoreCase))).Type!.Value);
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
    [InlineData("")]
    [InlineData("bogus")]
    [InlineData("FALSE")]
    public void UnknownDefaultFlagsRetainThePreviousImportPath(string value)
    {
        AssertMarkerColor(styles =>
        {
            var extra = new Style(new StyleName { Val = "Unrelated default" }) {
                Type = StyleValues.Paragraph, StyleId = "UnrelatedDefault" };
            extra.SetAttribute(new OpenXmlAttribute("w", "default",
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main", value));
            styles.Append(extra);
        });
    }

    [Theory]
    [InlineData("Normal")]
    [InlineData("nOrMaL")]
    [InlineData("NORMAL")]
    public void CharacterNormalNameCollisionsRetainThePreviousImportPath(string name)
    {
        AssertMarkerColor(styles => styles.Append(new Style(new StyleName { Val = name }) {
            Type = StyleValues.Character, StyleId = "CharacterNormal" }));
    }

    [Theory]
    [InlineData("Normal")]
    [InlineData("normal")]
    [InlineData("NORMAL")]
    public void ReservedIdCollisionsRetainThePreviousImportPath(string id)
    {
        AssertMarkerColor(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = id }));
    }

    [Theory]
    [InlineData("table")]
    [InlineData("numbering")]
    public void TableAndNumberingIdsUseParagraphDocumentDefaults(string type)
    {
        AssertMarkerColor(styles => styles.Elements<Style>()
            .Single(style => style.StyleId?.Value == "Normal").Type = type == "table" ? StyleValues.Table : StyleValues.Numbering, "#C08040");
    }

    private static void AssertMarkerColor(Action<Styles> mutate, string? expected = null)
    {
        using var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerCharacterNormalCycleDefaults/source/CycleDefaultOwnColor-green.docx")));
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, true);
        mutate(document.MainDocumentPart!.StyleDefinitionsPart!.Styles!);
        var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.Equal(expected == null ? null : "color:" + expected,
            (marker.GetAttribute("style") ?? "").Split(';').FirstOrDefault(property => property.StartsWith("color:", StringComparison.Ordinal))));
    }

}

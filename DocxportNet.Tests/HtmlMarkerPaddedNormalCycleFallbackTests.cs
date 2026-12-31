using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerPaddedNormalCycleFallbackTests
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
            "fixtures/docx/regressions/list-markers/HtmlMarkerPaddedNormalCycleFallback/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString(),
                row.GetProperty("cycleStyleIds").EnumerateArray().Select(v => v.GetString()!).ToArray(),
                row.GetProperty("definitionOrder").EnumerateArray().Select(v => v.GetString()!).ToArray(),
                row.GetProperty("wordCompatibleStyleMark").GetBoolean()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void UsesUnambiguousPaddedNormalAfterTheColorlessRepairedPrefix(string source, string? expected, string[] cycleIds, string[] order, bool wordCompatibleStyleMark)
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
        var normal = Assert.Single(styles.Where(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
            "Normal", StringComparison.OrdinalIgnoreCase)));
        Assert.Equal("Normal", normal.StyleName!.Val!.Value!.Trim(' '), ignoreCase: true);
        Assert.True(normal.Type == null || normal.Type.Value == StyleValues.Paragraph);
        Assert.False(string.IsNullOrWhiteSpace(normal.StyleId?.Value));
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
        AssertRetainedImportPath(styles =>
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
        AssertRetainedImportPath(styles => styles.Append(new Style(new StyleName { Val = name }) {
            Type = StyleValues.Character, StyleId = "CharacterNormal" }));
    }

    [Theory]
    [InlineData("Normal")]
    [InlineData("normal")]
    [InlineData("NORMAL")]
    public void ReservedIdCollisionsRetainThePreviousImportPath(string id)
    {
        AssertRetainedImportPath(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = id }));
    }

    [Theory]
    [InlineData(" Normal ")]
    [InlineData(" NORMAL ")]
    public void DuplicatePaddedNamesRetainThePreviousImportPath(string name)
    {
        AssertRetainedImportPath(styles => styles.Append(new Style(new StyleName { Val = name }) {
            Type = StyleValues.Paragraph, StyleId = "OtherNormal" }));
    }

    [Theory]
    [InlineData("character")]
    [InlineData("table")]
    [InlineData("numbering")]
    public void NonParagraphPaddedNamesRetainThePreviousImportPath(string type)
    {
        AssertRetainedImportPath(styles => styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal")
            .SetAttribute(new OpenXmlAttribute("w", "type", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", type)));
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    public void MissingOrPaddedIdsRetainThePreviousImportPath(string id)
    {
        AssertRetainedImportPath(styles => styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal").StyleId = id);
    }

    [Theory]
    [InlineData("\tNormal\t")]
    [InlineData("\u00a0Normal\u00a0")]
    public void OtherWhitespaceRetainsThePreviousImportPath(string name)
    {
        AssertRetainedImportPath(styles => styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal").StyleName!.Val = name);
    }

    private static void AssertRetainedImportPath(Action<Styles> mutate)
    {
        using var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerPaddedNormalCycleFallback/source/CycleDefaultOwnColor-green.docx")));
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, true);
        mutate(document.MainDocumentPart!.StyleDefinitionsPart!.Styles!);
        var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.DoesNotContain((marker.GetAttribute("style") ?? "").Split(';'),
            property => property.StartsWith("color:", StringComparison.Ordinal)));
    }

}

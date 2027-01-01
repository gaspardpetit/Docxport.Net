using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerNormalConflictAutomaticColorTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return root!.FullName;
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "fixtures/docx/regressions/list-markers/HtmlMarkerNormalConflictAutomaticColor/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString(), row.GetProperty("wordCompatibleStyleMark").GetBoolean()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void AutomaticOrAbsentNamedNormalBlocksConflictingIdPaint(string source, string? expected, bool wordCompatibleStyleMark)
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
                    $"Unexpected schema exception: {error.Id}: {error.Node?.LocalName}: {error.Description}"));
            }
        }
        var main = document.MainDocumentPart!;
        var definitions = main.StyleDefinitionsPart!.Styles!.Elements<Style>().ToArray();
        var named = Assert.Single(definitions.Where(style => string.Equals(style.StyleName?.Val?.Value,
            "Normal", StringComparison.OrdinalIgnoreCase)));
        var reserved = Assert.Single(definitions.Where(style => style.StyleId?.Value == "Normal"));
        Assert.NotSame(named, reserved);
        Assert.True(named.Type == null || named.Type.Value == StyleValues.Paragraph);
        Assert.False(string.IsNullOrWhiteSpace(named.StyleId?.Value));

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
    [InlineData("NormalAlias")]
    [InlineData("normalalias")]
    [InlineData("NORMALALIAS")]
    [InlineData("Normal")]
    [InlineData("normal")]
    [InlineData("NORMAL")]
    public void CaseCollidingIdsRetainThePreviousImportPath(string id)
        => AssertIdPaint(styles => styles.Append(new Style(new StyleName { Val = "Collision" }) {
            Type = StyleValues.Character, StyleId = id }));

    [Theory]
    [InlineData("Normal")]
    [InlineData(" Normal ")]
    public void AmbiguousNamesRetainThePreviousImportPath(string name)
        => AssertIdPaint(styles => styles.Append(new Style(new StyleName { Val = name }) {
            Type = StyleValues.Paragraph, StyleId = "AnotherNormal" }));

    [Theory]
    [InlineData("")]
    [InlineData(" NormalAlias ")]
    public void MissingOrPaddedNamedIdsRetainThePreviousImportPath(string id)
        => AssertIdPaint(styles => styles.Elements<Style>().Single(style => style.StyleId?.Value == "NormalAlias").StyleId = id);

    [Fact]
    public void UnknownDefaultFlagsRetainThePreviousImportPath()
    {
        AssertIdPaint(styles =>
        {
            var unrelated = new Style(new StyleName { Val = "Unrelated" }) {
                Type = StyleValues.Paragraph, StyleId = "Unrelated" };
            unrelated.SetAttribute(new OpenXmlAttribute("w", "default",
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "bogus"));
            styles.Append(unrelated);
        });
    }

    [Fact]
    public void UnsupportedThemeDeclarationsRetainThePreviousImportPath()
        => AssertIdPaint(styles => styles.Elements<Style>().Single(style => style.StyleId?.Value == "NormalAlias")
            .StyleRunProperties!.Color!.ThemeColor = ThemeColorValues.Accent1);

    [Fact]
    public void AlreadyBlackReservedPaintIsPreserved()
        => AssertIdPaint(styles => styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal")
            .StyleRunProperties!.Color!.Val = "000000", "#000000");

    private static void AssertIdPaint(Action<Styles> mutate, string expected = "#0000FF")
    {
        using var stream = new MemoryStream();
        stream.Write(File.ReadAllBytes(Path.Combine(Root(),
            "fixtures/docx/regressions/list-markers/HtmlMarkerNormalConflictAutomaticColor/source/NamedNormalIdConflictColor-auto.docx")));
        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, true);
        var styles = document.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
        mutate(styles);
        var markers = new HtmlParser().ParseDocument(DxpExport.ExportToString(document,
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()))).QuerySelectorAll(".dxp-marker");
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.Contains("color:" + expected, (marker.GetAttribute("style") ?? "").Split(';')));
    }
}

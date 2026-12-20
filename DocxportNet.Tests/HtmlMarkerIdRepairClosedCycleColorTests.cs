using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using System.Text.Json;

namespace DocxportNet.Tests;

public sealed class HtmlMarkerIdRepairClosedCycleColorTests
{
    private static string Root()
    {
        var root = new DirectoryInfo(AppContext.BaseDirectory);
        while (root != null && !Directory.Exists(Path.Combine(root.FullName, "fixtures"))) root = root.Parent;
        return root!.FullName;
    }

    public static IEnumerable<object?[]> Cases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(Root(), "fixtures/docx/regressions/list-markers/HtmlMarkerIdRepairClosedCycleColor/word-evidence.json")));
        foreach (var row in json.RootElement.GetProperty("cases").EnumerateArray())
            yield return [row.GetProperty("source").GetString()!, row.GetProperty("expectedCssColor").GetString(), row.GetProperty("wordCompatibleStyleMark").GetBoolean(), row.GetProperty("emptyId").GetBoolean()];
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void UsesDocumentDefaultsAfterClosedAncestorCyclesWithMissingOrEmptyNormalId(string source, string? expected, bool wordCompatibleStyleMark, bool emptyId)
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
        var styles = main.StyleDefinitionsPart!.Styles!;
        var normal = styles.Elements<Style>().FirstOrDefault(style =>
            string.Equals(style.StyleName?.Val?.Value, "Normal", StringComparison.OrdinalIgnoreCase)) ??
            styles.Elements<Style>().First();
        if (emptyId)
        {
            Assert.NotNull(normal.StyleId);
            Assert.Equal("", normal.StyleId.Value);
        }
        else Assert.Null(normal.StyleId);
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
}

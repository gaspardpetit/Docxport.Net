using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Pdf;
using PdfSharp.Fonts;
using System.Xml.Linq;

namespace DocxportNet.Tests;

public sealed class TableHeaderRowTests
{
    public static TheoryData<string?, string?, string?, bool, bool> HeaderCases => new()
    {
        { null, null, null, true, false },
        { "", null, null, true, true },
        { "true", null, null, true, true },
        { "false", null, null, true, false },
        { "0", null, null, true, false },
        { "off", null, null, true, false },
        { null, "", null, true, true },
        { null, "1", null, true, true },
        { null, "on", null, false, false },
        { null, "true", "false", true, false },
        { null, "false", "true", true, true },
        { "false", "true", null, true, false },
        { "true", "false", null, false, true }
    };

    [Theory]
    [MemberData(nameof(HeaderCases))]
    public void HtmlHonorsDirectAndInheritedHeaderFlags(string? direct, string? inherited,
        string? derived, bool firstRowLook, bool expected)
    {
        var html = DxpExport.ExportToString(Create(direct, inherited, derived, firstRowLook),
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()));
        var rows = XDocument.Parse(html).Descendants("tr").ToArray();

        Assert.Equal(expected, (string?)rows[0].Attribute("class") == "header-row");
        Assert.All(rows.Skip(1), row => Assert.Null(row.Attribute("class")));
    }

    [Theory]
    [MemberData(nameof(HeaderCases))]
    public void PdfRepeatsOnlyEnabledHeaders(string? direct, string? inherited,
        string? derived, bool firstRowLook, bool expected)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var bytes = DxpExport.ExportToBytes(Create(direct, inherited, derived, firstRowLook),
            new DxpFlowPdfVisitor());
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);

        Assert.True(pdf.NumberOfPages > 1);
        Assert.Contains("HeaderLabel", pdf.GetPage(1).Text);
        for (var pageNumber = 2; pageNumber <= pdf.NumberOfPages; pageNumber++)
            Assert.Equal(expected, pdf.GetPage(pageNumber).Text.Contains("HeaderLabel"));
        Assert.Contains("BodyRow20", pdf.GetPage(pdf.NumberOfPages).Text);
    }

    [Theory]
    [InlineData(null, "on", null, true)]
    [InlineData("off", "on", null, false)]
    [InlineData(null, "on", "off", false)]
    public void PdfHeadersWithFooterTablesMatchDirectFormatting(string? direct, string? inherited,
        string? derived, bool expected)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        using var styled = UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(
            Create(direct, inherited, derived, true, withFooter: true), new DxpFlowPdfVisitor()));
        using var control = UglyToad.PdfPig.PdfDocument.Open(DxpExport.ExportToBytes(
            Create(expected ? "on" : null, null, null, true, withFooter: true), new DxpFlowPdfVisitor()));

        Assert.Equal(control.NumberOfPages, styled.NumberOfPages);
        for (var pageNumber = 1; pageNumber <= styled.NumberOfPages; pageNumber++)
        {
            var actualPage = styled.GetPage(pageNumber);
            var expectedPage = control.GetPage(pageNumber);
            Assert.Equal(expectedPage.Text, actualPage.Text);
            Assert.Equal(expectedPage.Letters.Select(letter => Math.Round(letter.StartBaseLine.Y, 3)),
                actualPage.Letters.Select(letter => Math.Round(letter.StartBaseLine.Y, 3)));
        }
    }

    private static byte[] Create(string? direct, string? inherited, string? derived, bool firstRowLook,
        bool withFooter = false)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
        {
            var main = document.AddMainDocumentPart();
            var baseStyle = new Style { Type = StyleValues.Table, StyleId = "BaseHeader" };
            var derivedStyle = new Style(new BasedOn { Val = "BaseHeader" })
                { Type = StyleValues.Table, StyleId = "DerivedHeader" };
            if (inherited != null)
                baseStyle.Append(FirstRowStyle(inherited));
            if (derived != null)
                derivedStyle.Append(FirstRowStyle(derived));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(baseStyle, derivedStyle);
            var table = new Table(new TableProperties(new TableStyle { Val = "DerivedHeader" },
                new TableLook { FirstRow = firstRowLook }), new TableGrid(new GridColumn { Width = "4000" }));
            for (var rowIndex = 0; rowIndex <= 20; rowIndex++)
            {
                var properties = new TableRowProperties(new TableRowHeight
                    { Val = 720, HeightType = HeightRuleValues.Exact });
                if (rowIndex == 0 && direct != null)
                    properties.Append(Header(direct));
                table.Append(new TableRow(properties, new TableCell(new Paragraph(new Run(
                    new Text(rowIndex == 0 ? "HeaderLabel" : "BodyRow" + rowIndex))))));
            }
            main.Document = new Document(new Body(table, new SectionProperties(
                new PageSize { Width = 8000, Height = 6000 },
                new PageMargin { Top = 600, Bottom = 600, Left = 600, Right = 600 })));
            if (withFooter)
            {
                var footer = main.AddNewPart<FooterPart>();
                footer.Footer = new Footer(new Table(new TableRow(new TableCell(
                    new Paragraph(new Run(new Text("FooterLabel")))))));
                main.Document.Body!.GetFirstChild<SectionProperties>()!.PrependChild(
                    new FooterReference { Id = main.GetIdOfPart(footer), Type = HeaderFooterValues.Default });
            }
        }
        return stream.ToArray();
    }

    private static TableStyleProperties FirstRowStyle(string value) =>
        new(new TableStyleConditionalFormattingTableRowProperties(Header(value)))
            { Type = TableStyleOverrideValues.FirstRow };

    private static TableHeader Header(string value)
    {
        var header = new TableHeader();
        if (value.Length > 0)
            header.SetAttribute(new OpenXmlAttribute("w", "val",
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main", value));
        return header;
    }
}

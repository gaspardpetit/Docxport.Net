using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Pdf;
using DocxportNet.Walker.Context;
using PdfSharp.Fonts;
using System.Xml.Linq;

namespace DocxportNet.Tests;

public sealed class TableCellVerticalAlignmentTests
{
    [Theory]
    [InlineData("top", DxpComputedVerticalAlign.Top, false)]
    [InlineData("center", DxpComputedVerticalAlign.Middle, false)]
    [InlineData("bottom", DxpComputedVerticalAlign.Bottom, false)]
    [InlineData("top", DxpComputedVerticalAlign.Top, true)]
    [InlineData("center", DxpComputedVerticalAlign.Middle, true)]
    [InlineData("bottom", DxpComputedVerticalAlign.Bottom, true)]
    public void ResolvesBaseAndFirstRowTableStyleAlignment(string alignment,
        DxpComputedVerticalAlign expected, bool conditional)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(Create(alignment, conditional)), false);
        var table = package.MainDocumentPart!.Document!.Body!.GetFirstChild<Table>()!;
        var resolver = new DxpTableStyleResolver(package);
        var style = resolver.ResolveTableStyle(table.TableProperties, 2, 1);

        Assert.Equal(expected, DxpTableStyleResolver.ComputeCellStyle(style, null, 0, 0, 1, 1).VerticalAlign);
        Assert.Equal(conditional ? null : expected,
            DxpTableStyleResolver.ComputeCellStyle(style, null, 1, 0, 1, 1).VerticalAlign);
        var direct = new TableCellProperties(new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Top });
        Assert.Equal(DxpComputedVerticalAlign.Top,
            DxpTableStyleResolver.ComputeCellStyle(style, direct, 0, 0, 1, 1).VerticalAlign);
    }

    [Theory]
    [InlineData("top", "top", false)]
    [InlineData("center", "middle", false)]
    [InlineData("bottom", "bottom", false)]
    [InlineData("top", "top", true)]
    [InlineData("center", "middle", true)]
    [InlineData("bottom", "bottom", true)]
    public void HtmlUsesStyledCellAlignment(string alignment, string css, bool conditional)
    {
        string html = DxpExport.ExportToString(Create(alignment, conditional),
            new DxpHtmlVisitor(DxpHtmlVisitorConfig.CreateRichConfig()));
        var firstCell = XDocument.Parse(html).Descendants("td").First();

        Assert.Contains("vertical-align:" + css, (string?)firstCell.Attribute("style") ?? "");
    }

    [Theory]
    [InlineData("top", false)]
    [InlineData("center", false)]
    [InlineData("bottom", false)]
    [InlineData("top", true)]
    [InlineData("center", true)]
    [InlineData("bottom", true)]
    public void PdfStyledCellPositionsMatchDirectFormatting(string alignment, bool conditional)
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        byte[] styledBytes = DxpExport.ExportToBytes(Create(alignment, conditional), new DxpFlowPdfVisitor());
        byte[] directBytes = DxpExport.ExportToBytes(Create(alignment, conditional, direct: true), new DxpFlowPdfVisitor());
        using var styled = UglyToad.PdfPig.PdfDocument.Open(styledBytes);
        using var direct = UglyToad.PdfPig.PdfDocument.Open(directBytes);

        Assert.Equal(direct.NumberOfPages, styled.NumberOfPages);
        Assert.Equal(direct.GetPage(1).Text, styled.GetPage(1).Text);
        Assert.Equal(direct.GetPage(1).Letters.Select(letter => Math.Round(letter.StartBaseLine.Y, 3)),
            styled.GetPage(1).Letters.Select(letter => Math.Round(letter.StartBaseLine.Y, 3)));
    }

    private static byte[] Create(string alignment, bool conditional, bool direct = false)
    {
        var value = alignment switch
        {
            "center" => TableVerticalAlignmentValues.Center,
            "bottom" => TableVerticalAlignmentValues.Bottom,
            _ => TableVerticalAlignmentValues.Top
        };
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
        {
            var main = package.AddMainDocumentPart();
            var style = new Style { Type = StyleValues.Table, StyleId = "CellAlignment" };
            var cellProperties = new StyleTableCellProperties(new TableCellVerticalAlignment { Val = value });
            if (conditional)
                style.Append(new TableStyleProperties(cellProperties) { Type = TableStyleOverrideValues.FirstRow });
            else
                style.Append(cellProperties);
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(style);
            var table = new Table(new TableProperties(new TableStyle { Val = "CellAlignment" },
                new TableLook { FirstRow = true }), new TableGrid(new GridColumn { Width = "4000" }));
            for (int index = 0; index < 2; index++)
            {
                var properties = new TableCellProperties();
                if (direct && (!conditional || index == 0))
                    properties.Append(new TableCellVerticalAlignment { Val = value });
                table.Append(new TableRow(new TableRowProperties(new TableRowHeight
                    { Val = 1440, HeightType = HeightRuleValues.Exact }),
                    new TableCell(properties, new Paragraph(new Run(new Text(index == 0 ? "First" : "Second"))))));
            }
            main.Document = new Document(new Body(table));
        }
        return stream.ToArray();
    }
}

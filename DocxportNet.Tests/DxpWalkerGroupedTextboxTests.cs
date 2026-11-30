using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Core;
using DocxportNet.Visitors;
using DocxportNet.Walker;

namespace DocxportNet.Tests;

public sealed class DxpWalkerGroupedTextboxTests
{
    [Fact]
    public void GroupedDrawingVisitsAllTextboxesInOrderWithBalancedScopes()
    {
        var visitor = Walk(grouped: true);

        Assert.Equal(new[]
        {
            "text:Before", "drawing:begin",
            "textbox:begin", "text:First", "textbox:end",
            "textbox:begin", "text:Second", "textbox:end",
            "drawing:end", "text:After"
        }, visitor.Events);
    }

    [Fact]
    public void NonGroupedDrawingRetainsFirstTextboxTraversal()
    {
        var visitor = Walk(grouped: false);

        Assert.Equal(new[]
        {
            "text:Before", "drawing:begin",
            "textbox:begin", "text:First", "textbox:end",
            "drawing:end", "text:After"
        }, visitor.Events);
    }

    private static EventRecorder Walk(bool grouped)
    {
        // Two sibling shapes expose whether traversal stops after the first textbox.
        string shapes = Shape("First") + Shape("Second");
        string content = grouped ? $"<wpg:wgp>{shapes}</wpg:wgp>" : shapes;
        var drawing = new Drawing($"""
            <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                       xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
              <wp:inline>
                <wp:extent cx="914400" cy="914400"/>
                <wp:docPr id="1" name="Textboxes"/>
                <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
                  {content}
                </a:graphicData></a:graphic>
              </wp:inline>
            </w:drawing>
            """);
        Assert.Equal(2, drawing.Descendants<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBoxInfo2>().Count());

        using var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var main = document.AddMainDocumentPart();
        main.Document = new Document(new Body(new Paragraph(
            new Run(new Text("Before")), new Run(drawing), new Run(new Text("After")))));
        var visitor = new EventRecorder();
        new DxpWalker().Accept(document, visitor);
        return visitor;
    }

    private static string Shape(string text) => $"""
        <wps:wsp><wps:txbx><w:txbxContent>
          <w:p><w:r><w:t>{text}</w:t></w:r></w:p>
        </w:txbxContent></wps:txbx></wps:wsp>
        """;

    private sealed class EventRecorder : DxpVisitor
    {
        public EventRecorder() : base(null) { }

        public List<string> Events { get; } = new();

        public override IDisposable VisitDrawingBegin(Drawing drawing, DxpDrawingInfo? info, DxpIDocumentContext context)
        {
            Events.Add("drawing:begin");
            return DxpDisposable.Create(() => Events.Add("drawing:end"));
        }

        public override IDisposable VisitTextBoxContentBegin(TextBoxContent textbox, DxpIDocumentContext context)
        {
            Events.Add("textbox:begin");
            return DxpDisposable.Create(() => Events.Add("textbox:end"));
        }

        public override void VisitText(Text text, DxpIDocumentContext context)
            => Events.Add("text:" + text.Text);
    }
}

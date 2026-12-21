using DocxportNet.Visitors.Pdf;
using MigraDoc.DocumentObjectModel;
using MigraDoc.Rendering;
using PdfSharp.Fonts;
using SourceParagraph = DocumentFormat.OpenXml.Wordprocessing.Paragraph;

namespace DocxportNet.Tests;

public sealed class PdfParagraphFragmentTests
{
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ClonesKeepSourceIdentityAndInheritedState(bool cloneDocument, bool continuation)
    {
        var fragments = new DxpPdfParagraphFragments();
        var document = new Document();
        var section = document.AddSection();
        var root = section.AddParagraph("First");
        var second = section.AddParagraph("Second");
        var source = new SourceParagraph();
        fragments.RegisterSource(root, source, styleRefCandidate: true);
        fragments.RegisterContinuation(root, second, 5);
        int paragraphIndex = continuation ? 1 : 0;
        var clone = cloneDocument
            ? (Paragraph)document.Clone().Sections[0].Elements[paragraphIndex]
            : ((Paragraph)section.Elements[paragraphIndex]).Clone();

        Assert.True(fragments.TryGet(clone, out var identity));
        Assert.Same(source, identity.Source);
        Assert.Same(root, identity.Root);
        Assert.Same(root, fragments.RootOf(clone));
        Assert.Equal(continuation ? 5 : 0, identity.RenderedTextStart);
        Assert.Equal(paragraphIndex, identity.Index);
        Assert.True(identity.StyleRefCandidate);
        Assert.True(fragments.HasInheritedFlag(new HashSet<Paragraph> { root }, clone));
        var values = new Dictionary<Paragraph, double> { [root] = 6 };
        Assert.True(fragments.TryGetInheritedValue(values, clone, out var inherited));
        Assert.Equal(6, inherited);
        values[clone] = 3;
        Assert.True(fragments.TryGetInheritedValue(values, clone, out var local));
        Assert.Equal(3, local);
    }

    [Fact]
    public void ContinuationCanStartFromAClonedFragment()
    {
        var fragments = new DxpPdfParagraphFragments();
        var section = new Document().AddSection();
        var root = section.AddParagraph();
        var second = section.AddParagraph();
        var third = section.AddParagraph();
        fragments.RegisterSource(root, new SourceParagraph(), styleRefCandidate: false);
        fragments.RegisterContinuation(root, second, 5);

        fragments.RegisterContinuation(second.Clone(), third, 6);

        Assert.True(fragments.TryGet(third.Clone(), out var identity));
        Assert.Same(root, identity.Root);
        Assert.Equal(11, identity.RenderedTextStart);
        Assert.Equal(2, identity.Index);
        Assert.False(identity.StyleRefCandidate);
    }

    [Fact]
    public void ClearInvalidatesClonesAndPreventsContinuingThem()
    {
        var fragments = new DxpPdfParagraphFragments();
        var root = new Paragraph();
        fragments.RegisterSource(root, new SourceParagraph(), styleRefCandidate: true);
        var clone = root.Clone();

        fragments.Clear();
        var next = new Paragraph();
        fragments.RegisterContinuation(clone, next, 5);

        Assert.False(fragments.TryGet(clone, out _));
        Assert.False(fragments.TryGet(next, out _));
        Assert.Same(clone, fragments.RootOf(clone));
        Assert.False(fragments.HasInheritedFlag(new HashSet<Paragraph> { root }, clone));
    }

    [Fact]
    public void ReusingTheRootDoesNotReviveAnEarlierClone()
    {
        var fragments = new DxpPdfParagraphFragments();
        var root = new Paragraph();
        fragments.RegisterSource(root, new SourceParagraph(), styleRefCandidate: true);
        var oldClone = root.Clone();
        fragments.Clear();
        var nextSource = new SourceParagraph();

        fragments.RegisterSource(root, nextSource, styleRefCandidate: false);

        Assert.False(fragments.TryGet(oldClone, out _));
        Assert.True(fragments.TryGet(root.Clone(), out var identity));
        Assert.Same(nextSource, identity.Source);
        Assert.False(identity.StyleRefCandidate);
    }

    [Fact]
    public void RegistriesCannotResolveEachOthersClones()
    {
        var first = new DxpPdfParagraphFragments();
        var second = new DxpPdfParagraphFragments();
        var root = new Paragraph();
        first.RegisterSource(root, new SourceParagraph(), styleRefCandidate: true);
        var clone = root.Clone();

        Assert.True(first.TryGet(clone, out _));
        Assert.False(second.TryGet(clone, out _));
        var next = new Paragraph();
        second.RegisterContinuation(clone, next, 5);
        Assert.False(second.TryGet(next, out _));
    }

    [Fact]
    public void ClonedLayoutRetainsInheritedPaintOffsets()
    {
        GlobalFontSettings.FontResolver = PdfTextExportTests.FontResolver;
        var document = new Document();
        document.Styles[StyleNames.Normal]!.Font.Name = "Arial";
        document.Styles[StyleNames.Normal]!.Font.Size = 12;
        var root = document.AddSection().AddParagraph("Baseline");
        var fragments = new DxpPdfParagraphFragments();
        fragments.RegisterSource(root, new SourceParagraph(), styleRefCandidate: false);
        var offsets = new Dictionary<Paragraph, double> { [root] = 6 };
        var clonedDocument = document.Clone();
        var unshiftedDocument = document.Clone();

        double original = Baseline(document, fragments, offsets);
        double cloned = Baseline(clonedDocument, fragments, offsets);
        double unshifted = Baseline(unshiftedDocument, fragments, new Dictionary<Paragraph, double>());

        Assert.Equal(original, cloned, 3);
        Assert.Equal(6, Math.Abs(cloned - unshifted), 3);
    }

    private static double Baseline(Document document, DxpPdfParagraphFragments fragments,
        Dictionary<Paragraph, double> offsets)
    {
        var renderer = new PdfDocumentRenderer { Document = document };
        renderer.DocumentRenderer.ParagraphPaintBaselineOffset = (paragraph, _) =>
            fragments.TryGetInheritedValue(offsets, paragraph, out var offset) ? offset : null;
        renderer.RenderDocument();
        using var output = new MemoryStream();
        renderer.PdfDocument.Save(output, closeStream: false);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(output.ToArray());
        return pdf.GetPage(1).Letters.First().StartBaseLine.Y;
    }
}

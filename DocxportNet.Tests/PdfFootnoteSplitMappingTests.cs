using DocxportNet.Visitors.Pdf;

namespace DocxportNet.Tests;

public sealed class PdfFootnoteSplitMappingTests
{
    [Fact]
    public void MapsJoinedReferencesWithoutRemovingBodyDigits()
    {
        const string source = "The 2022 record has a neutral paragraph that continues on the next page";
        string[] rendered = ["123", "The", "2022", "record", "has", "a", "neutral",
            "paragraph", "that", "continues", "on", "the", "next", "page"];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 8,
            out var boundary, ["1", "2", "3"]));
        Assert.Equal(7, boundary);
        var paragraph = new MigraDoc.DocumentObjectModel.Document().AddSection().AddParagraph(source);
        Assert.True(DxpFootnoteParagraphSplitter.TrySplit(paragraph, boundary, out var continuation));
        Assert.True(DxpFootnoteParagraphSplitter.TryGetText(paragraph, out var first));
        Assert.True(DxpFootnoteParagraphSplitter.TryGetText(continuation!, out var second));
        Assert.Equal(source, first + second);
        Assert.False(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 8,
            out _, ["1", "2", "4"]));
    }

    [Theory]
    [InlineData("The following references.123 paragraph continues onto another page", 6, 5)]
    [InlineData("The following references. 123The record continues onto another page", 7, 6)]
    public void MapsMarkerSequencesAttachedToEitherEndOfAWord(string source, int fitting, int expected)
    {
        string[] rendered = source.Contains("record", StringComparison.Ordinal)
            ? ["123", "The", "following", "references.", "The", "record", "continues", "onto", "another", "page"]
            : ["123", "The", "following", "references.", "paragraph", "continues", "onto", "another", "page"];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, fitting,
            out var boundary, ["1", "2", "3"]));
        Assert.Equal(expected, boundary);
    }

    [Fact]
    public void PreservesAJoinedNumberThatAlsoOccursInBodyText()
    {
        const string source = "The 123 record has neutral text that continues later";
        string[] rendered = ["12", "The", "123", "record", "has", "neutral", "text", "that", "continues", "later"];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 4,
            out var boundary, ["1", "2", "3"]));
        Assert.Equal(3, boundary);
    }

    [Theory]
    [InlineData("", ",")]
    [InlineData("", ".")]
    [InlineData("", "kg")]
    [InlineData("ID", "")]
    [InlineData("(", ")")]
    [InlineData("", ".45")]
    public void PreservesBodyNumbersExtractedSeparatelyFromTheirAffixes(string prefix, string suffix)
    {
        string source = $"The {prefix}123{suffix} record1 continues2 later3";
        var rendered = new List<string> { "1", "The" };
        if (prefix.Length > 0) rendered.Add(prefix);
        rendered.Add("123");
        if (suffix.Length > 0) rendered.Add(suffix);
        rendered.Add("record");
        int fitting = rendered.Count;
        rendered.AddRange(["2", "continues", "3", "later"]);

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, fitting,
            out var boundary, ["1", "2", "3"]));
        Assert.Equal(3, boundary);
        var paragraph = new MigraDoc.DocumentObjectModel.Document().AddSection().AddParagraph(source);
        Assert.True(DxpFootnoteParagraphSplitter.TrySplit(paragraph, boundary, out var continuation));
        Assert.True(DxpFootnoteParagraphSplitter.TryGetText(paragraph, out var first));
        Assert.True(DxpFootnoteParagraphSplitter.TryGetText(continuation!, out var second));
        Assert.Equal(source, first + second);
    }

    [Theory]
    [InlineData("123", "1")]
    [InlineData("132", "1")]
    [InlineData("213", "1")]
    [InlineData("231", "1")]
    [InlineData("312", "1")]
    [InlineData("321", "1")]
    [InlineData("123", "11")]
    public void PreservesBodyNumbersWithAttachedReferenceSuffixes(string number, string reference)
    {
        string source = $"The {number}{reference} record2 continues3 later" +
            (reference == "11" ? "1 tail" : "");
        string[] rendered = reference == "11"
            ? [reference, "The", number, "2", "record", "3", "continues", "later", "1", "tail"]
            : [reference, "The", number, "2", "record", "3", "continues", "later"];
        string[] markers = reference == "11" ? ["1", "2", "3", "11"] : ["1", "2", "3"];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 5,
            out var boundary, markers));
        Assert.Equal(3, boundary);
        var paragraph = new MigraDoc.DocumentObjectModel.Document().AddSection().AddParagraph(source);
        Assert.True(DxpFootnoteParagraphSplitter.TrySplit(paragraph, boundary, out var continuation));
        Assert.True(DxpFootnoteParagraphSplitter.TryGetText(paragraph, out var first));
        Assert.True(DxpFootnoteParagraphSplitter.TryGetText(continuation!, out var second));
        Assert.Equal(source, first + second);
    }

    [Fact]
    public void KeepsOrdinaryYearsBesideSeparateReferences()
    {
        const string source = "Report 2022 supports repair19 and safety20 next section";
        string[] rendered = ["Report", "2022", "supports", "repair", "19", "and",
            "safety", "20", "next", "section"];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 6,
            out var boundary, ["19", "20", "21", "22"]));
        Assert.Equal(5, boundary);
    }

    [Fact]
    public void PrefersTheWholeReferenceOverItsSuffix()
    {
        const string source = "One bill,11 follows after two bills. 1 Continue here";
        string[] rendered = ["One", "11", "bill,", "follows", "after", "two", "bills.",
            "1", "Continue", "here"];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 6,
            out var boundary, ["1", "11"]));
        Assert.Equal(5, boundary);
    }

    [Fact]
    public void MapsReorderedReferencesAndSplitWords()
    {
        const string source = "Repair19 anti-competitive practices continue20 after approval.";
        string[] rendered = ["19", "Repair", "anti-", "competitive", "practices",
            "20", "continue", "after", "approval."];

        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 7,
            out var boundary, ["19", "20"]));
        Assert.Equal(4, boundary);
        Assert.False(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 3,
            out _, ["19", "20"]));
    }

    [Fact]
    public void DoesNotInventRepeatedReferencesFromOneKnownMarker()
    {
        const string source = "One two three";
        string[] rendered = ["11", "One", "two", "three"];

        Assert.False(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 3,
            out _, ["1"]));
        Assert.True(DxpFootnoteParagraphSplitter.TryMapRenderedSplit(source, rendered, 3,
            out var boundary, ["11"]));
        Assert.Equal(2, boundary);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(20)]
    public void RejectsInvalidSplitBoundaries(int fitting)
    {
        Assert.False(DxpFootnoteParagraphSplitter.TryMapRenderedSplit("First second third",
            ["123", "First", "second", "third"], fitting, out _, ["1", "2", "3"]));
    }

    [Fact]
    public void JoinedReferencesRequireKnownMarkers()
    {
        Assert.False(DxpFootnoteParagraphSplitter.TryMapRenderedSplit("First second third",
            ["123", "First", "second", "third"], 2, out _));
    }
}

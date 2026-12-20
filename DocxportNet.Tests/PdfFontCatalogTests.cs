using System.Buffers.Binary;
using System.Text;
using DocxportNet.Visitors.Pdf;

namespace DocxportNet.Tests;

public sealed class PdfFontCatalogTests
{
    [Fact]
    public void KeepsDisplayInLegacyFamilyWhenTypographicStyleContainsIt()
    {
        byte[] font = NameTable((1, "Aptos Display"), (2, "Regular"),
            (16, "Aptos"), (17, "Display"));

        Assert.True(DxpDirectoryPdfFontProvider.TryReadNames(font, out var family, out var style));
        Assert.Equal("Aptos Display", family);
        Assert.Equal("Display", style);
    }

    [Theory]
    [InlineData("Semibold", true, false)]
    [InlineData("Black", true, false)]
    [InlineData("Heavy", true, false)]
    [InlineData("Italic", false, true)]
    [InlineData("Oblique", false, true)]
    [InlineData("Bold Italic", true, true)]
    public void NamedStyleIsRegularWithinItsLegacyFamily(string style, bool intrinsicBold, bool intrinsicItalic)
    {
        string family = "Example " + style;
        WithCatalog(catalog =>
        {
            Assert.True(catalog.IsAvailable(family, false, false));
            var regular = Assert.IsType<DxpPdfFontFace>(catalog.Resolve(family, false, false));
            Assert.False(regular.SimulateBold);
            Assert.False(regular.SimulateItalic);
            var emphasized = Assert.IsType<DxpPdfFontFace>(catalog.Resolve(family, true, true));
            Assert.Equal(!intrinsicBold, emphasized.SimulateBold);
            Assert.Equal(!intrinsicItalic, emphasized.SimulateItalic);
        }, NameTable((1, family), (2, "Regular"), (16, "Example"), (17, style)));
    }

    [Theory]
    [InlineData("Bold", true, false)]
    [InlineData("Black", true, false)]
    [InlineData("Heavy", true, false)]
    [InlineData("Italic", false, true)]
    [InlineData("Oblique", false, true)]
    public void StyledFaceDoesNotSatisfyRegularFamilyRequest(string style, bool bold, bool italic)
    {
        WithCatalog(catalog =>
        {
            Assert.False(catalog.IsAvailable("Example", false, false));
            Assert.Null(catalog.Resolve("Example", false, false));
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve("Example", bold, italic));
            Assert.False(selected.SimulateBold);
            Assert.False(selected.SimulateItalic);
        }, NameTable((1, "Example"), (2, style), (16, "Example"), (17, style)));
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void RegularFaceStillSynthesizesMissingStyles(bool bold, bool italic)
    {
        WithCatalog(catalog =>
        {
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve("Example", bold, italic));
            Assert.Equal(bold, selected.SimulateBold);
            Assert.Equal(italic, selected.SimulateItalic);
        }, NameTable((1, "Example"), (2, "Regular")));
    }

    [Fact]
    public void ExactBoldFaceWinsOverRegularFaceWithSimulatedBold()
    {
        byte[] regular = NameTable((1, "Example"), (2, "Regular"));
        byte[] bold = NameTable((1, "Example"), (2, "Bold"));
        WithCatalog(catalog =>
        {
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve("Example", true, false));
            Assert.Equal(bold, selected.Data);
            Assert.False(selected.SimulateBold);
            Assert.False(selected.SimulateItalic);
        }, regular, bold);
    }

    [Theory]
    [InlineData("Black", false)]
    [InlineData("Heavy", false)]
    [InlineData("Black Italic", true)]
    [InlineData("Heavy Italic", true)]
    public void ExactBoldFaceWinsOverAlternativeWeight(string alternativeStyle, bool italic)
    {
        byte[] alternative = NameTable((1, "Example"), (2, alternativeStyle));
        byte[] bold = NameTable((1, "Example"), (2, italic ? "Bold Italic" : "Bold"));
        WithCatalog(catalog =>
        {
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve("Example", true, italic));
            Assert.Equal(bold, selected.Data);
            Assert.False(selected.SimulateBold);
            Assert.False(selected.SimulateItalic);
        }, alternative, bold);
    }

    [Theory]
    [InlineData("Black", false)]
    [InlineData("Black", true)]
    [InlineData("Heavy", false)]
    [InlineData("Heavy", true)]
    [InlineData("Semibold", false)]
    [InlineData("Semibold", true)]
    public void NamedWeightSelectsItsItalicCompanion(string weight, bool includeUpright)
    {
        string family = "Example " + weight;
        byte[] upright = NameTable((1, family), (2, "Regular"), (16, "Example"), (17, weight));
        byte[] italic = NameTable((1, family), (2, "Italic"), (16, "Example"), (17, weight + " Italic"));
        WithCatalog(catalog =>
        {
            Assert.Equal(includeUpright, catalog.IsAvailable(family, false, false));
            Assert.True(catalog.IsAvailable(family, false, true));
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve(family, false, true));
            Assert.Equal(italic, selected.Data);
            Assert.False(selected.SimulateBold);
            Assert.False(selected.SimulateItalic);
        }, includeUpright ? [upright, italic] : [italic]);
    }

    [Theory]
    [InlineData("Italic")]
    [InlineData("Oblique")]
    public void NamedSlantSelectsItsBoldCompanion(string slant)
    {
        string family = "Example " + slant;
        byte[] upright = NameTable((1, family), (2, "Regular"), (16, "Example"), (17, slant));
        byte[] bold = NameTable((1, family), (2, "Bold"), (16, "Example"), (17, "Bold " + slant));
        WithCatalog(catalog =>
        {
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve(family, true, false));
            Assert.Equal(bold, selected.Data);
            Assert.False(selected.SimulateBold);
            Assert.False(selected.SimulateItalic);
        }, upright, bold);
    }

    [Fact]
    public void TypographicFamilyKeepsItsTypographicStyleSelection()
    {
        WithCatalog(catalog =>
        {
            Assert.False(catalog.IsAvailable("Example", false, false));
            var selected = Assert.IsType<DxpPdfFontFace>(catalog.Resolve("Example", true, false));
            Assert.False(selected.SimulateBold);
        }, NameTable((1, "Legacy Family"), (2, "Regular"), (16, "Example"), (17, "Bold")));
    }

    private static void WithCatalog(Action<DxpDirectoryPdfFontProvider> verify, params byte[][] fonts)
    {
        string directory = Path.Combine(Path.GetTempPath(), "docxport-font-names-" + Guid.NewGuid());
        Directory.CreateDirectory(directory);
        try
        {
            for (int index = 0; index < fonts.Length; index++)
                File.WriteAllBytes(Path.Combine(directory, $"face-{index}.ttf"), fonts[index]);
            verify(new DxpDirectoryPdfFontProvider([directory]));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static byte[] NameTable(params (ushort Id, string Value)[] names)
    {
        byte[][] strings = names.Select(name => Encoding.BigEndianUnicode.GetBytes(name.Value)).ToArray();
        int tableLength = 6 + names.Length * 12 + strings.Sum(value => value.Length);
        byte[] font = new byte[28 + tableLength];
        BinaryPrimitives.WriteUInt32BigEndian(font.AsSpan(0, 4), 0x00010000);
        BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(4, 2), 1);
        Encoding.ASCII.GetBytes("name").CopyTo(font, 12);
        BinaryPrimitives.WriteUInt32BigEndian(font.AsSpan(20, 4), 28);
        BinaryPrimitives.WriteUInt32BigEndian(font.AsSpan(24, 4), (uint)tableLength);
        BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(30, 2), (ushort)names.Length);
        BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(32, 2), (ushort)(6 + names.Length * 12));
        int stringOffset = 0;
        for (int i = 0; i < names.Length; i++)
        {
            var record = font.AsSpan(34 + i * 12, 12);
            BinaryPrimitives.WriteUInt16BigEndian(record.Slice(0, 2), 3); // Windows Unicode
            BinaryPrimitives.WriteUInt16BigEndian(record.Slice(2, 2), 1);
            BinaryPrimitives.WriteUInt16BigEndian(record.Slice(4, 2), 0x0409);
            BinaryPrimitives.WriteUInt16BigEndian(record.Slice(6, 2), names[i].Id);
            BinaryPrimitives.WriteUInt16BigEndian(record.Slice(8, 2), (ushort)strings[i].Length);
            BinaryPrimitives.WriteUInt16BigEndian(record.Slice(10, 2), (ushort)stringOffset);
            strings[i].CopyTo(font, 34 + names.Length * 12 + stringOffset);
            stringOffset += strings[i].Length;
        }
        return font;
    }
}

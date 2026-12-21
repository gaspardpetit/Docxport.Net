using System.Buffers.Binary;
using System.Text;
using DocxportNet.Doc;

namespace DocxportNet.Tests;

public sealed class OpenTypePairPositioningTests
{
    [Theory]
    [InlineData(false, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public void MeasuresDirectAndExtensionPairPositioning(bool extension, ushort format)
    {
        var metrics = new DocOpenTypeAdvances(Font(Positioning(extension, format)));

        Assert.True(metrics.TryMeasure("AB", 12, out var unkerned));
        Assert.Equal(15, unkerned);
        Assert.True(metrics.TryMeasure("AB", 12, out var kerned, useKerning: true));
        Assert.Equal(14.4, kerned, 3);
        Assert.Equal(-0.6, metrics.KerningAdjustment('A', 'B', 12), 3);
        Assert.Equal(-0.6, metrics.LegacyKerningAdjustment('A', 'B', 12), 3);
        Assert.Equal(0, metrics.KerningAdjustment('B', 'A', 12));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void ExtensionUsesTheFullThirtyTwoBitOffset(ushort format)
    {
        var metrics = new DocOpenTypeAdvances(Font(Positioning(true, format, 70_000)));

        Assert.Equal(-0.6, metrics.KerningAdjustment('A', 'B', 12), 3);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(9)]
    public void IgnoresExtensionsOfUnsupportedLookupTypes(ushort lookupType)
    {
        byte[] positioning = Positioning(true, 1);
        Word(positioning, 58, lookupType);

        AssertUnkerned(positioning);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    public void IgnoresUnsupportedExtensionFormats(ushort format)
    {
        byte[] positioning = Positioning(true, 1);
        Word(positioning, 56, format);

        AssertUnkerned(positioning);
    }

    [Theory]
    [InlineData(0U)]
    [InlineData(7U)]
    [InlineData(24U)]
    [InlineData(uint.MaxValue)]
    public void IgnoresInvalidExtensionOffsets(uint offset)
    {
        byte[] positioning = Positioning(true, 1);
        Dword(positioning, 60, offset);

        AssertUnkerned(positioning);
    }

    [Theory]
    [InlineData(1, 57)]
    [InlineData(1, 63)]
    [InlineData(1, 64)]
    [InlineData(1, 73)]
    [InlineData(2, 79)]
    public void IgnoresTruncatedExtensionHeadersAndPairHeaders(ushort format, int length)
    {
        AssertUnkerned(Positioning(true, format)[..length]);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3)]
    public void IgnoresUnsupportedWrappedPairFormats(ushort format)
    {
        byte[] positioning = Positioning(true, 1);
        Word(positioning, 64, format);

        AssertUnkerned(positioning);
    }

    [Fact]
    public void ExtensionCannotReachBytesOutsideThePositioningTable()
    {
        byte[] positioning = Positioning(true, 1);
        byte[] font = Font(positioning);
        Dword(font, 12 + 5 * 16 + 12, 64);

        var metrics = new DocOpenTypeAdvances(font);

        Assert.Equal(0, metrics.KerningAdjustment('A', 'B', 12));
    }

    private static void AssertUnkerned(byte[] positioning)
    {
        var metrics = new DocOpenTypeAdvances(Font(positioning));
        Assert.True(metrics.TryMeasure("AB", 12, out var width, useKerning: true));
        Assert.Equal(15, width);
    }

    private static byte[] Positioning(bool extension, ushort format, int padding = 0)
    {
        int pairOffset = (extension ? 64 : 56) + padding;
        var data = new byte[pairOffset + (format == 1 ? 24 : 46)];
        Dword(data, 0, 0x00010000);
        Word(data, 4, 10);
        Word(data, 6, 30);
        Word(data, 8, 44);
        Word(data, 10, 1);
        Encoding.ASCII.GetBytes("latn").CopyTo(data, 12);
        Word(data, 16, 8);
        Word(data, 18, 4);
        Word(data, 24, 0xFFFF);
        Word(data, 26, 1);
        Word(data, 30, 1);
        Encoding.ASCII.GetBytes("kern").CopyTo(data, 32);
        Word(data, 36, 8);
        Word(data, 40, 1);
        Word(data, 44, 1);
        Word(data, 46, 4);
        Word(data, 48, extension ? (ushort)9 : (ushort)2);
        Word(data, 52, 1);
        Word(data, 54, 8);
        if (extension)
        {
            Word(data, 56, 1);
            Word(data, 58, 2);
            Dword(data, 60, (uint)(pairOffset - 56));
        }
        Word(data, pairOffset, format);
        Word(data, pairOffset + 4, 4);
        int coverageOffset = format == 1 ? 12 : 24;
        Word(data, pairOffset + 2, (ushort)coverageOffset);
        Word(data, pairOffset + coverageOffset, 1);
        Word(data, pairOffset + coverageOffset + 2, 1);
        Word(data, pairOffset + coverageOffset + 4, 1);
        if (format == 1)
        {
            Word(data, pairOffset + 8, 1);
            Word(data, pairOffset + 10, 18);
            Word(data, pairOffset + 18, 1);
            Word(data, pairOffset + 20, 2);
            Word(data, pairOffset + 22, unchecked((ushort)-50));
        }
        else
        {
            Word(data, pairOffset + 8, 30);
            Word(data, pairOffset + 10, 38);
            Word(data, pairOffset + 12, 2);
            Word(data, pairOffset + 14, 2);
            Word(data, pairOffset + 22, unchecked((ushort)-50));
            Word(data, pairOffset + 30, 1);
            Word(data, pairOffset + 32, 1);
            Word(data, pairOffset + 34, 1);
            Word(data, pairOffset + 36, 1);
            Word(data, pairOffset + 38, 1);
            Word(data, pairOffset + 40, 2);
            Word(data, pairOffset + 42, 1);
            Word(data, pairOffset + 44, 1);
        }
        return data;
    }

    private static byte[] Font(byte[] positioning)
    {
        var head = new byte[20];
        Word(head, 18, 1000);
        var hhea = new byte[36];
        Word(hhea, 34, 3);
        var maxp = new byte[6];
        Word(maxp, 4, 3);
        var hmtx = new byte[12];
        Word(hmtx, 4, 500);
        Word(hmtx, 8, 750);
        var cmap = new byte[44];
        Word(cmap, 2, 1);
        Word(cmap, 4, 3);
        Word(cmap, 6, 1);
        Dword(cmap, 8, 12);
        Word(cmap, 12, 4);
        Word(cmap, 14, 32);
        Word(cmap, 18, 4);
        Word(cmap, 26, 66);
        Word(cmap, 28, 0xFFFF);
        Word(cmap, 32, 65);
        Word(cmap, 34, 0xFFFF);
        Word(cmap, 36, unchecked((ushort)-64));
        Word(cmap, 38, 1);
        (string Tag, byte[] Data)[] tables =
            [("head", head), ("hhea", hhea), ("maxp", maxp), ("hmtx", hmtx), ("cmap", cmap), ("GPOS", positioning)];
        int offset = 12 + tables.Length * 16;
        var font = new byte[offset + tables.Sum(table => (table.Data.Length + 3) & ~3)];
        Dword(font, 0, 0x00010000);
        Word(font, 4, (ushort)tables.Length);
        for (int index = 0; index < tables.Length; index++)
        {
            int record = 12 + index * 16;
            Encoding.ASCII.GetBytes(tables[index].Tag).CopyTo(font, record);
            Dword(font, record + 8, (uint)offset);
            Dword(font, record + 12, (uint)tables[index].Data.Length);
            tables[index].Data.CopyTo(font, offset);
            offset += (tables[index].Data.Length + 3) & ~3;
        }
        return font;
    }

    private static void Word(byte[] data, int offset, ushort value) =>
        BinaryPrimitives.WriteUInt16BigEndian(data.AsSpan(offset), value);

    private static void Dword(byte[] data, int offset, uint value) =>
        BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(offset), value);
}

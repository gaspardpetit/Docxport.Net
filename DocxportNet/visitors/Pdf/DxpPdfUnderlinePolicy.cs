using MigraDoc.DocumentObjectModel;
using PdfSharp.Drawing;

namespace DocxportNet.Visitors.Pdf;

internal sealed class DxpPdfUnderlinePolicy
{
    private readonly Dictionary<(string Name, double Size, bool Bold, bool Italic, Underline Style), Geometry?> _cache = new();

    internal (double StrokeWidthFactor, double VerticalOffsetFactor)? GetGeometry(Font font)
        => Get(font) is { } geometry ? (geometry.WidthFactor, 0) : null;

    internal double? GetBaselineOffset(Font font) => Get(font)?.Offset;
    internal double? GetDoubleSeparation(Font font) => Get(font)?.Separation;
    internal (double AmplitudePoints, double HalfPeriodPoints)? GetWaveGeometry(Font font)
        => Get(font)?.Wave;

    private Geometry? Get(Font font)
    {
        if (font.Underline is not (Underline.Thick or Underline.Double or Underline.Wavy))
            return null;
        var key = (font.Name, font.Size.Point, font.Bold, font.Italic, font.Underline);
        if (_cache.TryGetValue(key, out var cached)) return cached;
        var style = (font.Bold ? XFontStyleEx.Bold : XFontStyleEx.Regular) |
            (font.Italic ? XFontStyleEx.Italic : XFontStyleEx.Regular);
        var metrics = new XFont(font.Name, font.Size.Point, style).Metrics;
        Geometry? result = null;
        if (metrics.UnitsPerEm > 0 && metrics.UnderlineThickness > 0 && metrics.Descent != 0)
        {
            var size = font.Size.Point;
            var position = -size * metrics.UnderlinePosition / metrics.UnitsPerEm;
            var thickness = size * metrics.UnderlineThickness / metrics.UnitsPerEm;
            var thickWidth = Math.Max(1.0, position / 2) + thickness / 2;
            result = font.Underline switch
            {
                Underline.Double => new(thickness / (2 * size), position / 2 + thickness / 4, thickWidth, null),
                Underline.Thick => new(thickWidth / (2 * size), position / 2 + thickWidth / 2, null, null),
                _ => Wave(size, position, thickness)
            };
        }
        _cache[key] = result;
        return result;
    }

    private static Geometry Wave(double size, double position, double thickness)
    {
        var height = Math.Max(0.6, Math.Max(0.3 * position, 0.8 * thickness));
        return new Geometry(0.24 / size, position / 2 + height / 2, null, (height / 2, 1.2));
    }

    private readonly record struct Geometry(double WidthFactor, double Offset,
        double? Separation, (double AmplitudePoints, double HalfPeriodPoints)? Wave);
}

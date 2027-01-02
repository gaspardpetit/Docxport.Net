using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Word;
using Microsoft.Extensions.Logging;
using System.Globalization;
using System.Xml.Linq;

namespace DocxportNet.Walker.Context;


public struct DxpEffectiveRunStyleBuilder
{
    public bool? Bold;
    public bool? Italic;
    public bool? Underline;
    public UnderlineValues? UnderlineValue;
    public bool? Strike;
    public bool? DoubleStrike;
    public bool? Superscript;
    public bool? Subscript;
    public bool? AllCaps;
    public bool? SmallCaps;
    public string? FontName;
    public int? FontSizeHalfPoints;
    public bool? Hidden;
    public string? ColorCss;
    public Color? Color;
    public string? Ligatures;

    public DxpStyleEffectiveRunStyle ToImmutable() => new(
        Bold ?? false,
        Italic ?? false,
        Underline ?? false,
        Strike ?? false,
        DoubleStrike ?? false,
        Superscript ?? false,
        Subscript ?? false,
        AllCaps ?? false,
        SmallCaps ?? false,
        FontName,
        FontSizeHalfPoints
    ) {
        Hidden = Hidden ?? false,
        ColorCss = ColorCss,
        Ligatures = Ligatures,
        UnderlineValue = UnderlineValue
    };

    public static DxpEffectiveRunStyleBuilder FromDefaults(RunPropertiesBaseStyle? defaults, Func<string, string?>? themeFontResolver = null)
    {
        var acc = new DxpEffectiveRunStyleBuilder();
        ApplyRunPropertiesBaseStyle(defaults, themeFontResolver, ref acc);
        return acc;
    }

    public static void ApplyStyleRunProperties(StyleRunProperties? rp, Func<string, string?>? themeFontResolver, ref DxpEffectiveRunStyleBuilder acc)
    {
        if (rp == null)
            return;

        ApplyStyle(
            rp.Bold, rp.Italic, rp.Underline, rp.Strike, rp.DoubleStrike,
            rp.VerticalTextAlignment, rp.RunFonts, rp.FontSize,
            rp.Caps, rp.SmallCaps, rp,
            themeFontResolver,
            ref acc
        );
    }

    public static void ApplyRunPropertiesBaseStyle(RunPropertiesBaseStyle? rp, Func<string, string?>? themeFontResolver, ref DxpEffectiveRunStyleBuilder acc)
    {
        if (rp == null)
            return;

        ApplyStyle(
            rp.Bold, rp.Italic, rp.Underline, rp.Strike, rp.DoubleStrike,
            rp.VerticalTextAlignment, rp.RunFonts, rp.FontSize,
            rp.Caps, rp.SmallCaps, rp,
            themeFontResolver,
            ref acc
        );
    }

    public static void ApplyRunProperties(RunProperties? rp, Func<string, string?>? themeFontResolver, ref DxpEffectiveRunStyleBuilder acc)
    {
        if (rp == null)
            return;

        ApplyStyle(
            rp.Bold, rp.Italic, rp.Underline, rp.Strike, rp.DoubleStrike,
            rp.VerticalTextAlignment, rp.RunFonts, rp.FontSize,
            rp.Caps, rp.SmallCaps, rp,
            themeFontResolver,
            ref acc
        );
    }


    private static void ApplyStyle(
        Bold? bold,
        Italic? italic,
        Underline? underline,
        Strike? strike,
        DoubleStrike? doubleStrike,
        VerticalTextAlignment? vAlign,
        RunFonts? fonts,
        FontSize? fontSize,
        Caps? caps,
        SmallCaps? smallCaps,
        OpenXmlElement runProperties,
        Func<string, string?>? themeFontResolver,
    ref DxpEffectiveRunStyleBuilder acc)
    {
        if (bold != null)
            acc.Bold = IsOn(bold.Val);
        if (italic != null)
            acc.Italic = IsOn(italic.Val);

        if (underline != null)
        {
            acc.Underline = underline.Val != null && underline.Val != UnderlineValues.None;
            acc.UnderlineValue = underline.Val?.Value;
        }

        if (strike != null)
            acc.Strike = IsOn(strike.Val);
        if (doubleStrike != null)
            acc.DoubleStrike = IsOn(doubleStrike.Val);

        if (vAlign != null)
        {
            var v = vAlign.Val?.Value;
            acc.Superscript = v == VerticalPositionValues.Superscript;
            acc.Subscript = v == VerticalPositionValues.Subscript;
        }

        if (caps != null)
            acc.AllCaps = IsOn(caps.Val);
        if (smallCaps != null)
            acc.SmallCaps = IsOn(smallCaps.Val);

        var vanish = runProperties.GetFirstChild<Vanish>();
        if (vanish != null)
            acc.Hidden = IsOn(vanish.Val);
        var webHidden = runProperties.GetFirstChild<WebHidden>();
        if (webHidden != null)
            acc.Hidden = IsOn(webHidden.Val);

        var color = runProperties.GetFirstChild<Color>();
        if (color != null)
        {
            acc.Color = color;
            var value = color.Val?.Value;
            acc.ColorCss = value?.Length == 6 && value.All(Uri.IsHexDigit) ? "#" + value : null;
        }

        const string word2010Namespace = "http://schemas.microsoft.com/office/word/2010/wordml";
        var ligatures = runProperties.ChildElements.FirstOrDefault(element =>
            element.LocalName == "ligatures" && element.NamespaceUri == word2010Namespace);
        if (ligatures != null)
            acc.Ligatures = ligatures.GetAttribute("val", word2010Namespace).Value;

        if (fonts != null)
        {
            string? asciiTheme = TryGetAttributeValue(fonts, "asciiTheme");
            string? highAnsiTheme = TryGetAttributeValue(fonts, "hAnsiTheme");

            string? resolvedFont =
                fonts.Ascii?.Value
                ?? fonts.HighAnsi?.Value
                ?? TryResolveThemeFont(asciiTheme, themeFontResolver)
                ?? TryResolveThemeFont(highAnsiTheme, themeFontResolver);

            if (!string.IsNullOrWhiteSpace(resolvedFont))
                acc.FontName = resolvedFont;
        }
        if (fontSize?.Val?.Value != null && int.TryParse(fontSize.Val.Value, out var hp))
            acc.FontSizeHalfPoints = hp;
    }

    private static string? TryGetAttributeValue(OpenXmlElement el, string localName)
    {
        foreach (var attr in el.GetAttributes())
        {
            if (string.Equals(attr.LocalName, localName, StringComparison.OrdinalIgnoreCase))
                return attr.Value;
        }

        // Some SDKs may not surface these as attributes; fall back to parsing the element XML.
        var xml = el.OuterXml;
        var needle = localName + "=\"";
        int start = xml.IndexOf(needle, StringComparison.OrdinalIgnoreCase);
        if (start < 0)
            return null;
        start += needle.Length;
        int end = xml.IndexOf('"', start);
        if (end < 0)
            return null;
        return xml.Substring(start, end - start);
    }

    private static string? TryResolveThemeFont(string? theme, Func<string, string?>? themeFontResolver)
    {
        if (string.IsNullOrWhiteSpace(theme) || themeFontResolver == null)
            return null;
        return themeFontResolver(theme!);
    }


    private static bool IsOn(OnOffValue? v)
        => v == null || v.Value; // in WordprocessingML, missing val often means "on"
}


public sealed class DxpStyleResolver : DxpIStyleResolver
{
    private readonly Styles? _styles;
    private readonly DxpStyleResolver? _numberingStyleResolver;
    private readonly ILogger? _logger;
    private readonly Dictionary<(string Id, StyleValues? Type), Style> _byIdType;
    private readonly Dictionary<string, List<Style>> _byIdAllTypes;

    private readonly RunPropertiesBaseStyle? _docDefaultRunProps;
    private readonly ParagraphPropertiesBaseStyle? _docDefaultParaProps;
    private readonly string? _themeMajorLatinFont;
    private readonly string? _themeMinorLatinFont;
    private readonly IReadOnlyDictionary<string, string> _themeColors;
    private readonly HashSet<string> _themeSrgbColorKeys;
    private readonly IReadOnlyDictionary<string, string> _themeColorMapping;

    public DxpStyleEffectiveIndentTwips GetIndentation(
    Paragraph p,
    DxpNumberingResolver? nr = null)
    {
        var acc = new IndentAcc();

        // 1) Document defaults (paragraph defaults)
        ApplyIndentation(_docDefaultParaProps?.Indentation, ref acc);

        // 2) Paragraph style chain (base -> ... -> direct style)
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var style in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph).Reverse())
        {
            var ind = style.StyleParagraphProperties?.Indentation;
            ApplyIndentation(ind, ref acc);
        }

        // 3) Numbering level indentation (if paragraph is in a list)
        if (nr != null)
        {
            var np = ResolveEffectiveNumPr(p);
            if (np != null)
            {
                var resolved = nr.ResolveLevel(np.NumId, np.Ilvl);
                if (resolved != null)
                {
                    var lvlInd = resolved.Value.lvl.PreviousParagraphProperties?.Indentation;
                    ApplyIndentation(lvlInd, ref acc);
                }
            }
        }

        // 4) Direct paragraph indentation (highest precedence)
        ApplyIndentation(p.ParagraphProperties?.Indentation, ref acc);

        return acc.ToImmutable();
    }

    // ---------------- helpers ----------------

    private struct IndentAcc
    {
        public int? Left;
        public int? Right;
        public int? FirstLine;
        public int? Hanging;

        public DxpStyleEffectiveIndentTwips ToImmutable() => new(Left, Right, FirstLine, Hanging);
    }

    private static int? ReadTwips(StringValue? v)
    {
        if (v?.Value == null)
            return null;
        return DxpMeasurement.TryParse(v.Value, out var measurement) ? measurement.Twips : null;
    }

    private static void ApplyIndentation(Indentation? ind, ref IndentAcc acc)
    {
        if (ind == null)
            return;

        int? left = ReadTwips(ind.Left) ?? ReadTwips(ind.Start);
        int? right = ReadTwips(ind.Right) ?? ReadTwips(ind.End);

        if (left != null)
            acc.Left = left;
        if (right != null)
            acc.Right = right;

        var firstLine = ReadTwips(ind.FirstLine);
        var hanging = ReadTwips(ind.Hanging);

        if (firstLine != null)
            acc.FirstLine = firstLine;
        if (hanging != null)
            acc.Hanging = hanging;
    }




    public DxpStyleResolver(WordprocessingDocument doc, ILogger? logger = null)
        : this(doc, logger, null, false)
    {
    }

    private DxpStyleResolver(WordprocessingDocument doc, ILogger? logger, Styles? numberingStyles, bool numberingView)
    {
        _logger = logger;
        _styles = numberingView ? numberingStyles : doc.MainDocumentPart?.StyleDefinitionsPart?.Styles;
        if (!numberingView && DxpNumberingResolver.NormalizeNumberingStyles(_styles,
            doc.MainDocumentPart?.NumberingDefinitionsPart?.Numbering) is { } normalized &&
            !ReferenceEquals(normalized, _styles))
            _numberingStyleResolver = new DxpStyleResolver(doc, null, normalized, true);
        _byIdType = new Dictionary<(string Id, StyleValues? Type), Style>(StyleLookupKeyComparer.Instance);
        _byIdAllTypes = new Dictionary<string, List<Style>>(StringComparer.Ordinal);

        int sameTypeOverrideCount = 0;
        foreach (var s in _styles?.Elements<Style>() ?? Enumerable.Empty<Style>())
        {
            var id = s.StyleId?.Value;
            if (string.IsNullOrEmpty(id))
                continue;

            var type = s.Type?.Value;
            var key = (id!, type);
            if (_byIdType.ContainsKey(key))
                sameTypeOverrideCount++;

            _byIdType[key] = s;

            if (!_byIdAllTypes.TryGetValue(id!, out var byType))
            {
                byType = new List<Style>();
                _byIdAllTypes[id!] = byType;
            }

            int existingTypeIndex = byType.FindIndex(x => x.Type?.Value == type);
            if (existingTypeIndex >= 0)
                byType[existingTypeIndex] = s; // last wins for same (id,type)
            else
                byType.Add(s);
        }

        var docDefaults = _styles?.DocDefaults;
        _docDefaultRunProps = docDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle;
        _docDefaultParaProps = docDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle;

        (_themeMajorLatinFont, _themeMinorLatinFont) = TryGetThemeLatinFonts(doc);
        _themeColors = ReadThemeColors(doc.MainDocumentPart?.ThemePart, out _themeSrgbColorKeys);
        _themeColorMapping = doc.MainDocumentPart?.DocumentSettingsPart?.Settings?
            .GetFirstChild<ColorSchemeMapping>()?.GetAttributes()
            .ToDictionary(attribute => attribute.LocalName, attribute => attribute.Value,
                StringComparer.OrdinalIgnoreCase) ??
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        int crossTypeSharedIds = _byIdAllTypes.Count(kvp => kvp.Value.Count > 1);
        if (sameTypeOverrideCount > 0)
            _logger?.LogDebug("Style resolver: applied {Count} same-type style overrides (last wins).", sameTypeOverrideCount);
        if (crossTypeSharedIds > 0)
            _logger?.LogDebug("Style resolver: found {Count} styleId values shared across multiple style types.", crossTypeSharedIds);
    }

    private static (string? majorLatin, string? minorLatin) TryGetThemeLatinFonts(WordprocessingDocument doc)
    {
        try
        {
            var themePart = doc.MainDocumentPart?.ThemePart;
            if (themePart == null)
                return (null, null);

            using var s = themePart.GetStream(FileMode.Open, FileAccess.Read);
            var xdoc = XDocument.Load(s);

            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var fontScheme = xdoc.Descendants(a + "fontScheme").FirstOrDefault();
            if (fontScheme == null)
                return (null, null);

            static string? LatinTypeface(XNamespace a, XElement? font)
                => font?.Element(a + "latin")?.Attribute("typeface")?.Value;

            var majorLatin = LatinTypeface(a, fontScheme.Element(a + "majorFont"));
            var minorLatin = LatinTypeface(a, fontScheme.Element(a + "minorFont"));
            return (majorLatin, minorLatin);
        }
        catch
        {
            return (null, null);
        }
    }

    private static IReadOnlyDictionary<string, string> ReadThemeColors(ThemePart? part, out HashSet<string> srgbColorKeys)
    {
        var colors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        srgbColorKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (part == null) return colors;
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var document = XDocument.Load(stream);
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var scheme = document.Descendants(drawing + "clrScheme").FirstOrDefault();
        if (scheme == null) return colors;
        foreach (var entry in scheme.Elements())
        {
            var color = entry.Elements().FirstOrDefault();
            var value = color?.Attribute("val")?.Value;
            var explicitSrgb = color?.Name == drawing + "srgbClr" &&
                value?.Length == 6 && value.All(Uri.IsHexDigit);
            if (value?.Length != 6 || !value.All(Uri.IsHexDigit))
                value = color?.Attribute("lastClr")?.Value;
            if (value?.Length == 6 && value.All(Uri.IsHexDigit))
            {
                colors[entry.Name.LocalName] = value;
                if (explicitSrgb) srgbColorKeys.Add(entry.Name.LocalName);
                else srgbColorKeys.Remove(entry.Name.LocalName);
            }
        }
        return colors;
    }

    internal string? ResolveMarkerGlyphThemeColor(Color? color) =>
        ResolveMarkerThemeColor(color?.ThemeColor?.Value, color?.ThemeTint?.Value, color?.ThemeShade?.Value);

    internal string? ResolveMarkerUnderlineThemeColor(Underline? underline) =>
        ResolveMarkerThemeColor(underline?.ThemeColor?.Value, underline?.ThemeTint?.Value, underline?.ThemeShade?.Value);

    private string? ResolveMarkerThemeColor(ThemeColorValues? theme, string? tint, string? shade)
    {
        if (!theme.HasValue) return null;
        // Word treats FF tint as inactive, allowing a shade to take effect.
        var useTint = tint != null && !string.Equals(tint, "FF", StringComparison.OrdinalIgnoreCase);
        var modifier = useTint ? tint : shade;
        var intermediate = modifier != null && modifier != "00" &&
            !string.Equals(modifier, "FF", StringComparison.OrdinalIgnoreCase);
        // Word ignores even near-matching marker RGB caches and maps colors once.
        // A presentation-only view leaves the source and body-run policy intact.
        var color = ResolveThemeRunColor(new Color { ThemeColor = theme.Value }, mapOnce: true, srgbOnly: intermediate);
        if (intermediate)
        {
            // Neutral colors need no HSL conversion. Word truncates the shared
            // channel after applying the modifier.
            if (color == null || modifier!.Length != 2 ||
                !byte.TryParse(modifier, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var amount) ||
                !uint.TryParse(color.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb))
                return null;
            var channel = (int)(rgb & 255);
            var green = (int)((rgb >> 8) & 255);
            var red = (int)(rgb >> 16);
            if (red == channel && green == channel)
            {
                var result = (channel * amount + (useTint ? 255 * (255 - amount) : 0)) / 255;
                return $"#{result:X2}{result:X2}{result:X2}";
            }
            // Fully saturated primary/secondary hues have only two channel
            // values, with min=0 or max=255. Modify doubled luminance exactly;
            // no hue/saturation conversion or floating-point rounding is needed.
            var minimum = Math.Min(red, Math.Min(green, channel));
            var maximum = Math.Max(red, Math.Max(green, channel));
            if ((minimum != 0 && maximum != 255) ||
                (red != minimum && red != maximum) ||
                (green != minimum && green != maximum) ||
                (channel != minimum && channel != maximum)) return null;
            var doubledLuminance = (minimum + maximum) * amount + (useTint ? 510 * (255 - amount) : 0);
            var low = Math.Max(0, doubledLuminance - 255 * 255) / 255;
            var high = Math.Min(255 * 255, doubledLuminance) / 255;
            int Channel(int value) => value == maximum ? high : low;
            return $"#{Channel(red):X2}{Channel(green):X2}{Channel(channel):X2}";
        }
        if (color == null || modifier != "00") return color;
        return useTint ? "#FFFFFF" : "#000000";
    }

    private string? ResolveThemeRunColor(Color? color, bool mapOnce = false, bool srgbOnly = false)
    {
        if (color?.ThemeColor?.Value is not { } theme) return null;
        var mappedKey = theme switch
        {
            var value when value == ThemeColorValues.Dark1 => "dark1",
            var value when value == ThemeColorValues.Light1 => "light1",
            var value when value == ThemeColorValues.Dark2 => "dark2",
            var value when value == ThemeColorValues.Light2 => "light2",
            var value when value == ThemeColorValues.Text1 => "t1",
            var value when value == ThemeColorValues.Background1 => "bg1",
            var value when value == ThemeColorValues.Text2 => "t2",
            var value when value == ThemeColorValues.Background2 => "bg2",
            var value when value == ThemeColorValues.Hyperlink => "hyperlink",
            var value when value == ThemeColorValues.FollowedHyperlink => "followedHyperlink",
            var value when value == ThemeColorValues.Accent1 => "accent1",
            var value when value == ThemeColorValues.Accent2 => "accent2",
            var value when value == ThemeColorValues.Accent3 => "accent3",
            var value when value == ThemeColorValues.Accent4 => "accent4",
            var value when value == ThemeColorValues.Accent5 => "accent5",
            var value when value == ThemeColorValues.Accent6 => "accent6",
            _ => null
        };
        if (mappedKey == null) return null;
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (true)
        {
            if (!visited.Add(mappedKey))
                throw new InvalidDataException("The DOCX theme color mapping contains a cycle.");
            if (!_themeColorMapping.TryGetValue(mappedKey, out var next) ||
                string.Equals(next, mappedKey, StringComparison.OrdinalIgnoreCase))
                break;
            mappedKey = next;
            // Marker mappings are one-step aliases in Word, even for chains or
            // cycles. Existing body callers retain their default traversal.
            if (mapOnce) break;
        }
        var schemeKey = mappedKey switch
        {
            "dark1" or "text1" or "t1" => "dk1",
            "light1" or "background1" or "bg1" => "lt1",
            "dark2" or "text2" or "t2" => "dk2",
            "light2" or "background2" or "bg2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            _ => mappedKey
        };
        // System-color caches need the user's current palette, not just lastClr.
        if (srgbOnly && !_themeSrgbColorKeys.Contains(schemeKey)) return null;
        if (!_themeColors.TryGetValue(schemeKey, out var rgb)) return null;
        var tint = color.ThemeTint?.Value;
        var shade = color.ThemeShade?.Value;
        var resolved = tint == null && shade == null ? rgb :
            DxpThemeColor.ApplyLuminance(rgb, tint ?? shade!, tint != null) ?? rgb;
        if (color.Val?.Value is { Length: 6 } cached &&
            uint.TryParse(cached, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var cachedRgb) &&
            uint.TryParse(resolved, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var resolvedRgb) &&
            Math.Abs((int)(cachedRgb >> 16) - (int)(resolvedRgb >> 16)) <= 1 &&
            Math.Abs((int)((cachedRgb >> 8) & 255) - (int)((resolvedRgb >> 8) & 255)) <= 1 &&
            Math.Abs((int)(cachedRgb & 255) - (int)(resolvedRgb & 255)) <= 1)
            return "#" + cached;
        return "#" + resolved;
    }

    private string? ResolveThemeFont(string themeRef)
    {
        if (string.IsNullOrWhiteSpace(themeRef))
            return null;

        if (themeRef.StartsWith("minor", StringComparison.OrdinalIgnoreCase))
            return string.IsNullOrWhiteSpace(_themeMinorLatinFont) ? null : _themeMinorLatinFont;
        if (themeRef.StartsWith("major", StringComparison.OrdinalIgnoreCase))
            return string.IsNullOrWhiteSpace(_themeMajorLatinFont) ? null : _themeMajorLatinFont;

        return null;
    }

    private bool TryGetStyle(string styleId, StyleValues preferredType, out Style style)
    {
        if (_byIdType.TryGetValue((styleId, preferredType), out var typedStyle))
        {
            style = typedStyle;
            return true;
        }

        if (!_byIdAllTypes.TryGetValue(styleId, out var candidates) || candidates.Count == 0)
        {
            style = null!;
            return false;
        }

        if (candidates.Count == 1)
        {
            style = candidates[0];
            _logger?.LogDebug(
                "Style resolver fallback: styleId '{StyleId}' requested as {PreferredType}, using sole candidate type {ResolvedType}.",
                styleId,
                preferredType,
                style.Type?.Value);
            return true;
        }

        // Prefer the context type when available among multiple candidates.
        var contextCandidate = candidates.FirstOrDefault(s => s.Type?.Value == preferredType);
        if (contextCandidate != null)
        {
            style = contextCandidate;
            _logger?.LogDebug(
                "Style resolver fallback: styleId '{StyleId}' requested as {PreferredType}, selected context-matching candidate.",
                styleId,
                preferredType);
            return true;
        }

        style = candidates[0];
        _logger?.LogDebug(
            "Style resolver fallback: styleId '{StyleId}' requested as {PreferredType}, no matching type found among {CandidateCount} candidates; using first candidate type {ResolvedType}.",
            styleId,
            preferredType,
            candidates.Count,
            style.Type?.Value);
        return true;
    }

    private sealed class StyleLookupKeyComparer : IEqualityComparer<(string Id, StyleValues? Type)>
    {
        public static readonly StyleLookupKeyComparer Instance = new();

        public bool Equals((string Id, StyleValues? Type) x, (string Id, StyleValues? Type) y)
            => string.Equals(x.Id, y.Id, StringComparison.Ordinal) && x.Type == y.Type;

        public int GetHashCode((string Id, StyleValues? Type) obj)
        {
            unchecked
            {
                int hash = 17;
                hash = (hash * 31) + StringComparer.Ordinal.GetHashCode(obj.Id);
                hash = (hash * 31) + (obj.Type.HasValue ? obj.Type.Value.GetHashCode() : 0);
                return hash;
            }
        }
    }

    public DxpStyleInfo? GetStyleInfo(string? styleId)
        => GetStyleInfo(styleId, StyleValues.Paragraph);

    private DxpStyleInfo? GetStyleInfo(string? styleId, StyleValues preferredType)
    {
        if (string.IsNullOrEmpty(styleId))
            return null;
        if (!TryGetStyle(styleId!, preferredType, out var s))
            return null;

        return new DxpStyleInfo(
            StyleId: s.StyleId?.Value ?? styleId!,
            Name: s.StyleName?.Val?.Value,
            Type: s.Type?.Value,
            BasedOnStyleId: s.BasedOn?.Val?.Value
        );
    }

    public IReadOnlyList<DxpStyleInfo> GetStyleChain(string? styleId)
        => GetStyleChain(styleId, StyleValues.Paragraph);

    private IReadOnlyList<DxpStyleInfo> GetStyleChain(string? styleId, StyleValues preferredType)
    {
        var result = new List<DxpStyleInfo>();
        var seen = new HashSet<(string Id, StyleValues? Type)>(StyleLookupKeyComparer.Instance);

        var current = styleId;
        while (!string.IsNullOrEmpty(current))
        {
            if (!TryGetStyle(current!, preferredType, out var style))
                break;

            var resolvedKey = (current!, style.Type?.Value);
            if (!seen.Add(resolvedKey))
                break;

            var info = new DxpStyleInfo(
                StyleId: style.StyleId?.Value ?? current!,
                Name: style.StyleName?.Val?.Value,
                Type: style.Type?.Value,
                BasedOnStyleId: style.BasedOn?.Val?.Value);

            result.Add(info);
            current = info.BasedOnStyleId;
        }

        return result; // [direct, parent, grandparent, ...]
    }

    public IReadOnlyList<DxpStyleInfo> GetParagraphStyleChain(Paragraph p)
    {
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        return GetStyleChain(pStyleId, StyleValues.Paragraph);
    }


    internal bool ResolveListMarkerStyleCaps(ParagraphProperties? paragraph)
    {
        if (_numberingStyleResolver != null)
            return _numberingStyleResolver.ResolveListMarkerStyleCaps(paragraph);
        var styleId = paragraph?.ParagraphStyleId?.Val?.Value;
        if (string.IsNullOrEmpty(styleId))
            styleId = _styles?.Elements<Style>().FirstOrDefault(style =>
                style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true)?.StyleId?.Value;
        bool? ReadCaps(OpenXmlElement? properties)
        {
            // Word also accepts style/pPr/rPr even though the schema does not.
            var caps = properties?.ChildElements.FirstOrDefault(child =>
                child.LocalName == "caps" && child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            if (caps == null) return null;
            var value = caps.GetAttribute("val", caps.NamespaceUri).Value;
            return value != "0" && value != "false" && value != "off";
        }
        bool? styleCaps = null, styleMarkCaps = null;
        foreach (var style in EnumerateStyleChain(styleId, StyleValues.Paragraph))
        {
            var ownCaps = ReadCaps(style.StyleRunProperties);
            var ownMarkCaps = ReadCaps(style.StyleParagraphProperties?.ChildElements.FirstOrDefault(child =>
                child.LocalName == "rPr" && child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
            // A mark-only declaration supplies the style value. When both
            // locations exist, Word inherits the mark value as a separate toggle.
            styleCaps ??= ownCaps ?? ownMarkCaps;
            if (ownCaps != null) styleMarkCaps ??= ownMarkCaps;
        }
        var inherited = styleCaps ?? ReadCaps(_docDefaultRunProps) ?? false;
        return styleMarkCaps == true ? !inherited : inherited;
    }

    internal Color? ResolveListMarkerStyleColor(string? styleId)
    {
        if (_numberingStyleResolver != null)
            return _numberingStyleResolver.ResolveListMarkerStyleColor(styleId);
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        Color? Read(OpenXmlElement? properties)
        {
            var node = properties?.ChildElements.FirstOrDefault(child => child.LocalName == "color" && child.NamespaceUri == word);
            if (node == null) return null;
            if (node is Color color) return color;
            // Word accepts style-mark properties that the strict schema exposes
            // as unknown elements. Read attributes without rewriting that source.
            var copy = new Color();
            copy.SetAttributes(node.GetAttributes());
            return copy;
        }
        Color? ReadStyleColor(Style? candidate)
        {
            if (Read(candidate?.StyleRunProperties) is { } runColor) return runColor;
            var mark = candidate?.StyleParagraphProperties?.ChildElements.FirstOrDefault(child => child.LocalName == "rPr" && child.NamespaceUri == word);
            return Read(mark);
        }
        string? MarkerRgb(Color? color)
        {
            if (color?.ThemeColor != null) return ResolveMarkerGlyphThemeColor(color);
            return color?.Val?.Value is { Length: 6 } rgb &&
                uint.TryParse(rgb, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _)
                ? "#" + rgb.ToUpperInvariant() : null;
        }
        Style? Find(string? id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            if (_byIdType.TryGetValue((id!, StyleValues.Paragraph), out var paragraphStyle)) return paragraphStyle;
            return _byIdType.TryGetValue((id!, null), out var untypedStyle) ? untypedStyle : null;
        }
        Color? ReadNormalConflictColor(Style? candidate, bool repairConflictingId = false, bool allowSpaceOnlyId = false, string? repairedAliasId = null)
        {
            if (ReadStyleColor(candidate) is { } ownColor) return ownColor;
            if (string.IsNullOrWhiteSpace(candidate?.StyleId?.Value) && !repairConflictingId && !allowSpaceOnlyId) return null;
            var ancestry = new List<Style>();
            var ancestryIds = new HashSet<string>(StringComparer.Ordinal);
            for (var style = candidate; style != null; style = repairConflictingId &&
                (style.BasedOn?.Val?.Value == DxpWordBuiltInStyleId.wdStyleNormal ||
                 (repairedAliasId != null && style.BasedOn?.Val?.Value == repairedAliasId))
                    ? candidate : Find(style.BasedOn?.Val?.Value))
            {
                // Word discards cyclic Normal ancestry before applying usable document defaults.
                if (!ancestryIds.Add(style.StyleId?.Value ?? "")) return Read(_docDefaultRunProps);
                ancestry.Add(style);
            }
            foreach (var ancestor in ancestry.Skip(1))
                if (ReadStyleColor(ancestor) is { } inheritedColor) return inheritedColor;
            // Word uses document defaults when named Normal's acyclic chain has no color.
            return Read(_docDefaultRunProps);
        }
        var selected = Find(styleId) ?? _styles?.Elements<Style>().FirstOrDefault(style =>
            (style.Type == null || style.Type.Value == StyleValues.Paragraph) && style.Default?.Value == true);
        // The selected style's own declarations need no basedOn traversal.
        // Word retains it even when the imported inheritance chain is cyclic.
        if (ReadStyleColor(selected) is { } ownColor) return ownColor;
        var chain = new List<Style>();
        var seen = new Dictionary<string, int>(StringComparer.Ordinal);
        int? cycleStart = null;
        for (var style = selected; style != null; style = Find(style.BasedOn?.Val?.Value))
        {
            var id = style.StyleId?.Value ?? "";
            if (seen.TryGetValue(id, out var firstIndex))
            {
                cycleStart = firstIndex;
                break;
            }
            seen.Add(id, chain.Count);
            chain.Add(style);
        }
        // Declarations before the cyclic segment do not depend on its repair.
        // The cycle entry is handled separately below; selected own declarations were read above.
        var readableCount = cycleStart ?? chain.Count;
        for (var i = 0; i < readableCount; i++)
        {
            var style = chain[i];
            if (ReadStyleColor(style) is { } color) return color;
            if (cycleStart.HasValue)
            {
                // Word drops Normal's cyclic ancestry and uses document defaults.
                // Reserved names on custom IDs follow this rule even without a default flag.
                if (string.Equals(style.StyleId?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.Ordinal) ||
                    string.Equals(style.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase))
                    return Read(_docDefaultRunProps);
            }
        }
        // Word retains the entry style's own color when an ordinary style
        // inherits it from outside the cycle, including cycles containing a
        // default/Normal style. Ordinary cycles use the import cut point below.
        if (cycleStart.HasValue)
        {
            var entry = chain[cycleStart.Value];
            if (ReadStyleColor(entry) is { } entryColor) return entryColor;
            var cycleMembers = chain.Skip(cycleStart.Value).ToArray();
            var cycleDefinitions = _styles?.Elements<Style>().Where(candidate =>
                cycleMembers.Any(member => ReferenceEquals(member, candidate))).ToList() ?? new List<Style>();
            var ambiguousCycle = cycleMembers.Any(member =>
            {
                var id = member.StyleId?.Value;
                return string.IsNullOrWhiteSpace(id) || id != id!.Trim() ||
                    (member.Default is { } flag && flag.InnerText is not ("0" or "false" or "off")) ||
                    string.Equals(id, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(member.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase) ||
                    _styles?.Elements<Style>().Count(candidate => string.Equals(candidate.StyleId?.Value,
                        id, StringComparison.OrdinalIgnoreCase)) != 1;
            });
            var ordinaryCycle = cycleMembers.Length > 1 && !ambiguousCycle &&
                !cycleMembers.Any(member => string.Equals(member.StyleName?.Val?.Value?.Trim(),
                    DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase));
            if (ordinaryCycle)
            {
                // Word removes the forward basedOn link declared last. Earlier
                // deferred links survive, including entry-first and selected cycles.
                var cut = 0;
                var lastForwardDefinition = -1;
                for (var i = 0; i < cycleMembers.Length; i++)
                {
                    var definition = cycleDefinitions.IndexOf(cycleMembers[i]);
                    var parent = cycleDefinitions.IndexOf(cycleMembers[(i + 1) % cycleMembers.Length]);
                    if (parent > definition && definition > lastForwardDefinition)
                    {
                        cut = i;
                        lastForwardDefinition = definition;
                    }
                }
                for (var i = 1; i <= cut; i++)
                    if (ReadStyleColor(cycleMembers[i]) is { } color) return color;
                var definitions = _styles?.Elements<Style>().ToArray() ?? Array.Empty<Style>();
                var paragraphStyles = definitions.Where(style => style.Type == null || style.Type.InnerText == "paragraph").ToArray();
                var duplicateNormals = definitions.Where(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
                    DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (duplicateNormals.Length == 2)
                {
                    var missingDefault = duplicateNormals[0];
                    var usableNormal = duplicateNormals[1];
                    var missingLast = string.IsNullOrEmpty(usableNormal.StyleId?.Value) &&
                        usableNormal.Default?.InnerText is ("1" or "true" or "on");
                    if (missingLast) (missingDefault, usableNormal) = (usableNormal, missingDefault);
                    var usableId = usableNormal.StyleId?.Value;
                    var duplicateOwn = Read(usableNormal.StyleRunProperties);
                    var duplicateRgb = duplicateOwn?.ThemeColor == null ? MarkerRgb(duplicateOwn) : null;
                    // Declaration order selects the qualified Normal. A later
                    // missing-ID default uses its repaired ancestry instead of the earlier RGB.
                    if (missingDefault.Type?.InnerText == "paragraph" &&
                        (usableNormal.Type == null || usableNormal.Type.InnerText == "paragraph") &&
                        duplicateNormals.All(style => string.Equals(style.StyleName?.Val?.Value,
                            DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) &&
                        string.IsNullOrEmpty(missingDefault.StyleId?.Value) &&
                        missingDefault.Default?.InnerText is "1" or "true" or "on" &&
                        ReadStyleColor(missingDefault) == null &&
                        !string.IsNullOrWhiteSpace(usableId) && usableId == usableId!.Trim() &&
                        definitions.Count(style => string.Equals(style.StyleId?.Value, usableId, StringComparison.OrdinalIgnoreCase)) == 1 &&
                        definitions.Count(style => string.IsNullOrWhiteSpace(style.StyleId?.Value)) == 1 &&
                        !definitions.Any(style => string.Equals(style.StyleId?.Value?.Trim(),
                            DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) &&
                        paragraphStyles.Count(style => style.Default?.InnerText is "1" or "true" or "on") == 1 &&
                        !paragraphStyles.Any(style => style.Default is { } flag &&
                            flag.InnerText is not ("0" or "false" or "off" or "1" or "true" or "on")) &&
                        duplicateRgb != null && duplicateRgb != "#000000")
                    {
                        if (!missingLast) return duplicateOwn;
                        var regularAncestry = true;
                        var visited = new HashSet<Style>();
                        for (var ancestor = missingDefault; visited.Add(ancestor);)
                        {
                            var parentId = ancestor.BasedOn?.Val?.Value;
                            if (string.IsNullOrEmpty(parentId) || parentId == DxpWordBuiltInStyleId.wdStyleNormal || parentId == usableId) break;
                            if (parentId != parentId!.Trim() ||
                                definitions.Count(style => string.Equals(style.StyleId?.Value, parentId, StringComparison.OrdinalIgnoreCase)) != 1 ||
                                Find(parentId) is not { } parent)
                            {
                                regularAncestry = false;
                                break;
                            }
                            ancestor = parent;
                        }
                        if (regularAncestry)
                        {
                            // Word coalesces the duplicate Normal identity: references
                            // to the earlier usable ID close back on this missing-ID style.
                            var laterFallback = ReadNormalConflictColor(missingDefault, repairConflictingId: true, repairedAliasId: usableId);
                            var fallbackRgb = laterFallback?.ThemeColor == null ? MarkerRgb(laterFallback) : null;
                            if (fallbackRgb != null && fallbackRgb != "#000000") return laterFallback;
                        }
                    }
                }
                var reserved = definitions.Where(style => string.Equals(style.StyleId?.Value?.Trim(),
                    DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (!paragraphStyles.Any(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
                        DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) &&
                    !definitions.Any(style => style.Type != null && style.Type.InnerText != "paragraph" &&
                        string.Equals(style.StyleName?.Val?.Value?.Trim(), DxpWordBuiltInStyleId.wdStyleNormal,
                            StringComparison.OrdinalIgnoreCase) &&
                        (style.Type.InnerText != "character" || style.StyleName!.Val!.Value != "Normal" ||
                         cycleStart == 0 || !ReferenceEquals(cycleDefinitions.FirstOrDefault(), entry))) &&
                    paragraphStyles.All(style => !string.IsNullOrWhiteSpace(style.StyleId?.Value) &&
                        style.StyleId!.Value == style.StyleId.Value!.Trim()) &&
                    reserved.Length <= 1 && reserved.All(style => style.StyleId!.Value == style.StyleId.Value!.Trim()) &&
                    !paragraphStyles.Any(style => style.Default is { } flag &&
                        flag.InnerText is not ("0" or "false" or "off" or "1" or "true" or "on")))
                {
                    // Word supplies an implicit paragraph Normal from document
                    // defaults; unrelated defaults and character names do not supply it.
                    var implicitColor = Read(_docDefaultRunProps);
                    var implicitRgb = MarkerRgb(implicitColor);
                    if (implicitColor == null || implicitRgb != null ||
                        (implicitColor.ThemeColor == null && implicitColor.Val?.Value == "auto"))
                    {
                        var implicitBlack = implicitRgb == null || implicitRgb == "#000000";
                        var guardedFallback = cycleStart == 0 || !ReferenceEquals(cycleDefinitions.FirstOrDefault(), entry);
                        if (!implicitBlack || !guardedFallback)
                        {
                            var previousDefault = paragraphStyles.FirstOrDefault(style =>
                                style.Default?.InnerText is "1" or "true" or "on");
                            var previousColor = previousDefault?.StyleId?.Value == DxpWordBuiltInStyleId.wdStyleNormal
                                ? ReadStyleColor(previousDefault) : null;
                            var previousRgb = MarkerRgb(previousColor);
                            if (implicitBlack && (previousRgb == null || previousRgb == "#000000"))
                                return previousColor;
                            return implicitColor;
                        }
                    }
                }
            }
            if (cycleStart == 0 || !ReferenceEquals(cycleDefinitions.FirstOrDefault(), entry))
            {
                // Keep the prior path for identities requiring separate import repair.
                if (ambiguousCycle || (cycleStart == 0 && !ordinaryCycle)) return null;
                if (!ordinaryCycle)
                {
                    var previousIndex = cycleDefinitions.FindIndex(candidate => ReferenceEquals(candidate, entry));
                    foreach (var ancestor in cycleMembers.Skip(1))
                    {
                        var index = cycleDefinitions.FindIndex(candidate => ReferenceEquals(candidate, ancestor));
                        if (index < 0 || index >= previousIndex) break;
                        if (ReadStyleColor(ancestor) is { } color) return color;
                        previousIndex = index;
                    }
                }
                // A colorless repaired prefix can inherit Normal's fallback.
                // Keep identity/default-flag import ambiguities on their old path.
                var definitions = _styles?.Elements<Style>().ToArray() ?? Array.Empty<Style>();
                if (definitions.Any(style => (style.Type == null || style.Type.InnerText == "paragraph") &&
                    style.Default is { } flag && flag.InnerText is not ("0" or "false" or "off" or "1" or "true" or "on")))
                    return null;
                var normals = definitions.Where(style => string.Equals(style.StyleName?.Val?.Value,
                    DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (normals.Length == 0)
                {
                    var paddedNormals = definitions.Where(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
                        DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)).ToArray();
                    if (paddedNormals.Length != 0)
                    {
                        // Word recognizes ASCII-space-padded Normal names without
                        // rewriting their source identity. Keep ambiguous imports guarded.
                        var normal = paddedNormals[0];
                        var id = normal.StyleId?.Value;
                        if (paddedNormals.Length != 1 ||
                            !string.Equals(normal.StyleName?.Val?.Value?.Trim(' '),
                                DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase) ||
                            (normal.Type is { } paddedType && paddedType.InnerText != "paragraph") ||
                            string.IsNullOrWhiteSpace(id) || id != id!.Trim() ||
                            definitions.Count(style => string.Equals(style.StyleId?.Value, id, StringComparison.OrdinalIgnoreCase)) != 1 ||
                            definitions.Any(style => !ReferenceEquals(style, normal) && string.Equals(style.StyleId?.Value,
                                DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)))
                            return null;
                        return ReadNormalConflictColor(normal);
                    }
                    // Word supplies an implicit Normal from document defaults,
                    // rather than the unrelated default style's own declarations.
                    // Non-paragraph styles with this ID do not supply paragraph defaults.
                    // Reserved-ID collisions still need import repair.
                    var reservedIds = definitions.Where(style => string.Equals(style.StyleId?.Value,
                        DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)).ToArray();
                    if (reservedIds.Length > 1 ||
                        (reservedIds.Length == 1 && reservedIds[0].Type is { } reservedType &&
                         reservedType.InnerText is not ("paragraph" or "character" or "table" or "numbering")))
                        return null;
                    return Read(_docDefaultRunProps);
                }
                if (normals.Length != 1 ||
                    (normals[0].Type is { } normalType && normalType.InnerText != "paragraph"))
                    return null;
                if (definitions.Any(style => !ReferenceEquals(style, normals[0]) && string.Equals(
                    style.StyleId?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)))
                {
                    var normal = normals[0];
                    var id = normal.StyleId?.Value;
                    var conflicts = definitions.Where(style => string.Equals(style.StyleId?.Value?.Trim(),
                        DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)).ToArray();
                    var rgb = MarkerRgb(ReadNormalConflictColor(normal));
                    var own = Read(normal.StyleRunProperties);
                    // Word retains an own RGB declaration on an otherwise unique
                    // ASCII-space-padded named ID. Do not normalize the source graph.
                    var paddedOwnId = !string.IsNullOrWhiteSpace(id) && id != id!.Trim(' ') &&
                        id.Trim(' ') == id.Trim() && own?.ThemeColor == null &&
                        MarkerRgb(own) is { } ownRgb && ownRgb != "#000000" &&
                        definitions.Count(style => string.Equals(style.StyleId?.Value?.Trim(),
                            id.Trim(), StringComparison.OrdinalIgnoreCase)) == 1;
                    // An ordinary repaired cycle can still use named Normal's
                    // usable color. Preserve black output and other import boundaries.
                    if (!ordinaryCycle || string.IsNullOrWhiteSpace(id) || (id != id!.Trim() && !paddedOwnId) ||
                        definitions.Count(style => string.Equals(style.StyleId?.Value, id, StringComparison.OrdinalIgnoreCase)) != 1 ||
                        definitions.Count(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
                            DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) != 1 ||
                        conflicts.Length != 1 || conflicts[0].StyleId?.Value != DxpWordBuiltInStyleId.wdStyleNormal ||
                        (conflicts[0].Type is { } conflictType && conflictType.InnerText != "paragraph") ||
                        conflicts[0].Default?.InnerText is not ("1" or "true" or "on") ||
                        string.IsNullOrWhiteSpace(conflicts[0].StyleName?.Val?.Value) ||
                        rgb == null || rgb == "#000000")
                        return null;
                }
            }
            // Share the existing Normal fallback policy with a colorless prefix.
            var fallback = _styles?.Elements<Style>().FirstOrDefault(style =>
                (style.Type == null || style.Type.Value == StyleValues.Paragraph) && style.Default?.Value == true);
            if (fallback != null &&
                string.Equals(fallback.StyleId?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.Ordinal) &&
                !string.IsNullOrWhiteSpace(fallback.StyleName?.Val?.Value) &&
                !string.Equals(fallback.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase))
            {
                var namedNormal = _styles?.Elements<Style>().FirstOrDefault(style =>
                    (style.Type == null || style.Type.Value == StyleValues.Paragraph) &&
                    string.Equals(style.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase));
                var definitionsForRepair = _styles?.Elements<Style>().ToArray() ?? Array.Empty<Style>();
                var namedNormalId = namedNormal?.StyleId?.Value;
                var spaceOnlyId = !string.IsNullOrEmpty(namedNormalId) && namedNormalId!.Trim(' ').Length == 0 &&
                    definitionsForRepair.Count(style => string.IsNullOrWhiteSpace(style.StyleId?.Value)) == 1;
                var repairConflictingId = namedNormal != null && (string.IsNullOrEmpty(namedNormalId) || spaceOnlyId) &&
                    definitionsForRepair.Count(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
                        DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) == 1 &&
                    definitionsForRepair.Count(style => string.Equals(style.StyleId?.Value?.Trim(),
                        DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) == 1 &&
                    !definitionsForRepair.Any(style => (style.Type == null || style.Type.InnerText == "paragraph") &&
                        style.Default is { } flag && flag.InnerText is not ("0" or "false" or "off" or "1" or "true" or "on"));
                // Missing IDs rebind exact Normal references to the repaired style.
                // ASCII-space-only IDs retain their actual ancestry references in Word.
                var namedColor = ReadNormalConflictColor(namedNormal, repairConflictingId && !spaceOnlyId,
                    allowSpaceOnlyId: repairConflictingId && spaceOnlyId);
                if (namedColor != null &&
                    (namedColor.ThemeColor != null ? ResolveMarkerGlyphThemeColor(namedColor) != null :
                     namedColor.Val?.Value is { Length: 6 } rgb &&
                     uint.TryParse(rgb, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _)))
                    return namedColor;
                // Auto or exhausted ancestry still selects named Normal in Word.
                // Keep unsupported colors and ambiguous import identities on their old path.
                if (namedNormal != null && (namedColor == null ||
                    (namedColor.ThemeColor == null && namedColor.Val?.Value == "auto")))
                {
                    var definitions = _styles?.Elements<Style>().ToArray() ?? Array.Empty<Style>();
                    var id = namedNormal.StyleId?.Value;
                    if ((repairConflictingId || (!string.IsNullOrWhiteSpace(id) && id == id!.Trim() &&
                        definitions.Count(style => string.Equals(style.StyleId?.Value, id, StringComparison.OrdinalIgnoreCase)) == 1)) &&
                        definitions.Count(style => string.Equals(style.StyleId?.Value,
                            DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) == 1 &&
                        definitions.Count(style => string.Equals(style.StyleName?.Val?.Value?.Trim(),
                            DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) == 1 &&
                        !definitions.Any(style => (style.Type == null || style.Type.InnerText == "paragraph") &&
                            style.Default is { } flag && flag.InnerText is not ("0" or "false" or "off" or "1" or "true" or "on")))
                    {
                        var existingColor = ReadStyleColor(fallback);
                        if (string.Equals(existingColor?.ThemeColor != null ?
                            ResolveMarkerGlyphThemeColor(existingColor) : "#" + existingColor?.Val?.Value,
                            "#000000", StringComparison.OrdinalIgnoreCase))
                            return existingColor;
                        return namedColor;
                    }
                }
            }
            if (fallback == null ||
                !(string.Equals(fallback.StyleId?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.Ordinal) ||
                  string.Equals(fallback.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)))
            {
                // Word prefers named Normal to an ordinary flagged paragraph default.
                fallback = _styles?.Elements<Style>().FirstOrDefault(style =>
                    (style.Type == null || style.Type.Value == StyleValues.Paragraph) &&
                    string.Equals(style.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase));
            }
            if (ReadStyleColor(fallback) is { } fallbackColor) return fallbackColor;
            // Word can repair an unambiguous Normal with a missing or empty ID.
            // Other missing-ID identities still require import repair before traversal.
            var repairMissingId = string.IsNullOrEmpty(fallback?.StyleId?.Value) &&
                _styles?.Elements<Style>().Count(style => string.Equals(style.StyleName?.Val?.Value,
                    DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) == 1 &&
                _styles?.Elements<Style>().Any(style => string.Equals(style.StyleId?.Value,
                    DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase)) == false;
            if ((string.IsNullOrWhiteSpace(fallback?.StyleId?.Value) && !repairMissingId) ||
                !string.Equals(fallback?.StyleName?.Val?.Value, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.OrdinalIgnoreCase))
                return null;
            // Normal can inherit its fallback color, but Word repairs cyclic
            // ancestry differently. Validate the known chain before reading it.
            var fallbackChain = new List<Style>();
            var fallbackSeen = new HashSet<string>(StringComparer.Ordinal);
            for (var style = fallback; style != null;)
            {
                // Word discards Normal's cyclic ancestry, including nearer declarations.
                if (!fallbackSeen.Add(style.StyleId?.Value ?? ""))
                {
                    fallbackChain.Clear();
                    break;
                }
                fallbackChain.Add(style);
                var parentId = style.BasedOn?.Val?.Value;
                var parent = Find(parentId);
                if (repairMissingId && !string.IsNullOrEmpty(parentId) && parent == null)
                {
                    // Word assigns this reserved ID to the unambiguous Normal above.
                    // Only an exact reference closes that cycle; other missing IDs end ancestry.
                    if (string.Equals(parentId, DxpWordBuiltInStyleId.wdStyleNormal, StringComparison.Ordinal))
                        fallbackChain.Clear();
                    break;
                }
                style = parent;
            }
            Color? inheritedColor = null;
            foreach (var ancestor in fallbackChain.Skip(1))
            {
                inheritedColor = ReadStyleColor(ancestor);
                if (inheritedColor != null) break;
            }
            // Exhausted or discarded ancestry falls through to document defaults in Word.
            var result = inheritedColor ?? Read(_docDefaultRunProps);
            // Preserve an already correct implicit-black marker for missing-ID repair.
            if (repairMissingId && string.Equals(result?.ThemeColor != null ?
                ResolveMarkerGlyphThemeColor(result) : "#" + result?.Val?.Value,
                "#000000", StringComparison.OrdinalIgnoreCase)) return null;
            return result;
        }
        return cycleStart.HasValue ? null : Read(_docDefaultRunProps);
    }

    internal bool ResolveListMarkerStrike(ParagraphProperties? paragraph, NumberingSymbolRunProperties? level)
    {
        if (_numberingStyleResolver != null)
            return _numberingStyleResolver.ResolveListMarkerStrike(paragraph, level);
        bool? Read(OpenXmlElement? properties)
        {
            var strike = properties?.ChildElements.FirstOrDefault(child => child.LocalName == "strike" &&
                child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            if (strike == null) return null;
            var value = strike.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == "val" &&
                attribute.NamespaceUri == strike.NamespaceUri).Value;
            return value is not ("0" or "false" or "off");
        }
        var styleId = paragraph?.ParagraphStyleId?.Val?.Value;
        if (string.IsNullOrEmpty(styleId))
            styleId = _styles?.Elements<Style>().FirstOrDefault(style =>
                style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true)?.StyleId?.Value;
        bool? styleStrike = null, styleMarkStrike = null;
        foreach (var style in EnumerateStyleChain(styleId, StyleValues.Paragraph))
        {
            var own = Read(style.StyleRunProperties);
            var mark = Read(style.StyleParagraphProperties?.ChildElements.FirstOrDefault(child =>
                child.LocalName == "rPr" && child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
            // Word folds a mark-only declaration into the style value. With both
            // locations present, the mark supplies a separately inherited toggle.
            styleStrike ??= own ?? mark;
            if (own != null) styleMarkStrike ??= mark;
        }
        var inherited = styleStrike ?? Read(_docDefaultRunProps) ?? false;
        if (styleMarkStrike == true) inherited = !inherited;
        return Read(level) ?? Read(paragraph?.ParagraphMarkRunProperties) ?? inherited;
    }

    internal bool ResolveListMarkerDoubleStrike(ParagraphProperties? paragraph, NumberingSymbolRunProperties? level)
    {
        if (_numberingStyleResolver != null)
            return _numberingStyleResolver.ResolveListMarkerDoubleStrike(paragraph, level);
        bool? Read(OpenXmlElement? properties)
        {
            var value = properties?.ChildElements.FirstOrDefault(child => child.LocalName == "dstrike" &&
                child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            if (value == null) return null;
            var flag = value.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == "val" &&
                attribute.NamespaceUri == value.NamespaceUri).Value;
            return flag is not ("0" or "false" or "off");
        }
        if ((Read(level) ?? Read(paragraph?.ParagraphMarkRunProperties)) is bool direct) return direct;
        var styleId = paragraph?.ParagraphStyleId?.Val?.Value;
        if (string.IsNullOrEmpty(styleId))
            styleId = _styles?.Elements<Style>().FirstOrDefault(style =>
                style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true)?.StyleId?.Value;
        foreach (var style in EnumerateStyleChain(styleId, StyleValues.Paragraph))
        {
            // Unlike single strike, Word does not apply a separate style-mark
            // toggle for double strike: the style's own run declaration wins.
            var mark = style.StyleParagraphProperties?.ChildElements.FirstOrDefault(child =>
                child.LocalName == "rPr" && child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            if ((Read(style.StyleRunProperties) ?? Read(mark)) is bool inherited) return inherited;
        }
        return Read(_docDefaultRunProps) ?? false;
    }

    // ASCII marker sizes, including ordinary LTR and numeric RTL inheritance.
    // Keep these marker rules out of body-run layout.
    internal int? ResolveAsciiListMarkerFontSize(ParagraphProperties? paragraph,
        NumberingSymbolRunProperties? level, string text)
    {
        if (_numberingStyleResolver != null)
            return _numberingStyleResolver.ResolveAsciiListMarkerFontSize(paragraph, level, text);
        if (text.Length == 0 || !text.All(character => character is >= ' ' and <= '~'))
            return null;
        var styleId = paragraph?.ParagraphStyleId?.Val?.Value;
        if (string.IsNullOrEmpty(styleId))
            styleId = _styles?.Elements<Style>().FirstOrDefault(style =>
                style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true)?.StyleId?.Value;
        var chain = EnumerateStyleChain(styleId, StyleValues.Paragraph).ToArray();
        var direction = paragraph?.GetFirstChild<BiDi>();
        foreach (var style in chain)
            direction ??= style.StyleParagraphProperties?.GetFirstChild<BiDi>();
        direction ??= _docDefaultParaProps?.GetFirstChild<BiDi>();
        var rtl = direction != null && direction.Val?.Value != false;
        var numericRtl = rtl && text.Any(character => character is >= '0' and <= '9') &&
            text.All(character => character is >= '0' and <= '9' or '(' or ')' or '[' or ']' or '.' or '-' or ' ');
        // Other neutral RTL labels need their own script-context verification.
        if (rtl && !numericRtl && !text.Any(character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z'))
            return null;
        bool On(string name)
        {
            var property = level?.ChildElements.FirstOrDefault(child => child.LocalName == name &&
                child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            if (property == null) return false;
            var value = property.GetAttribute("val", property.NamespaceUri).Value;
            return value is not ("0" or "false" or "off");
        }
        // Word uses sz for explicit level sizing unless cs is on and rtl is
        // off. Numeric RTL labels (including common delimiters) use szCs.
        var complex = numericRtl || (On("cs") && !On("rtl"));

        string? Size(OpenXmlElement? properties) => properties?.ChildElements.FirstOrDefault(child =>
            child.LocalName == (complex ? "szCs" : "sz") && child.NamespaceUri ==
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main")?
            .GetAttribute("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main").Value;
        OpenXmlElement? StyleMark(Style style) => style.StyleParagraphProperties?.ChildElements.FirstOrDefault(child =>
            child.LocalName == "rPr" && child.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
        bool NeedsScriptOrScalingResolution(OpenXmlElement? properties) => properties?.ChildElements.Any(child =>
        {
            if (child.NamespaceUri != "http://schemas.openxmlformats.org/wordprocessingml/2006/main") return false;
            var value = child.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == "val" &&
                attribute.NamespaceUri == child.NamespaceUri).Value;
            if (child.LocalName is "cs" or "rtl" or "smallCaps") return value is not ("0" or "false" or "off");
            if (child.LocalName == "vertAlign") return value != "baseline";
            var hint = child.LocalName == "rFonts" ? child.GetAttributes().FirstOrDefault(attribute =>
                attribute.LocalName == "hint" && attribute.NamespaceUri == child.NamespaceUri).Value : null;
            return !string.IsNullOrEmpty(hint) && hint != "default";
        }) == true;
        var size = Size(level);
        // Inherit normal sizes only in unambiguous LTR contexts. Keep inherited
        // complex flags, font hints and scaled-glyph cases on their existing path.
        var inheritNormal = size == null && !complex && !rtl &&
            !NeedsScriptOrScalingResolution(level) &&
            !NeedsScriptOrScalingResolution(paragraph?.ParagraphMarkRunProperties) &&
            !NeedsScriptOrScalingResolution(_docDefaultRunProps) &&
            chain.All(style => !NeedsScriptOrScalingResolution(StyleMark(style)) &&
                !NeedsScriptOrScalingResolution(style.StyleRunProperties));
        if (numericRtl || inheritNormal)
        {
            size ??= Size(paragraph?.ParagraphMarkRunProperties);
            foreach (var style in chain)
                // Word folds normal-size style-mark values into that style,
                // with its own run size taking precedence. Keep RTL rules intact.
                size ??= numericRtl ? Size(StyleMark(style)) ?? Size(style.StyleRunProperties)
                    : Size(style.StyleRunProperties) ?? Size(StyleMark(style));
            size ??= Size(_docDefaultRunProps);
        }
        return int.TryParse(size, NumberStyles.Integer, CultureInfo.InvariantCulture, out var halfPoints) && halfPoints > 0
            ? halfPoints : null;
    }

    public DxpStyleEffectiveRunStyle ResolveRunStyle(Paragraph p, Run r)
    {
        // 1) Start with doc defaults
        var acc = DxpEffectiveRunStyleBuilder.FromDefaults(_docDefaultRunProps, ResolveThemeFont);

        // 2) Apply paragraph style chain (paragraph style's rPr affects runs)
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        if (string.IsNullOrWhiteSpace(pStyleId))
            pStyleId = DxpWordBuiltInStyleId.wdStyleNormal;
        ApplyParagraphStyleChainRunProps(pStyleId, ref acc);

        // 3) Apply direct paragraph run properties (pPr/rPr)
        var paraRunProps = p.ParagraphProperties?.GetFirstChild<RunProperties>();
        DxpEffectiveRunStyleBuilder.ApplyRunProperties(paraRunProps, ResolveThemeFont, ref acc);

        // 4) Apply character style chain (rStyle)
        var rStyleId = r.RunProperties?.RunStyle?.Val?.Value;
        ApplyCharacterStyleChainRunProps(rStyleId, ref acc);

        // 5) Apply direct run formatting (highest precedence)
        DxpEffectiveRunStyleBuilder.ApplyRunProperties(r.RunProperties, ResolveThemeFont, ref acc);

        acc.ColorCss = ResolveThemeRunColor(acc.Color) ?? acc.ColorCss;

        return acc.ToImmutable();
    }

    public string? ResolveRunLanguage(Paragraph p, Run r)
    {
        // Highest precedence: direct run lang
        var lang = r.RunProperties?.Languages?.Val?.Value;
        if (!string.IsNullOrEmpty(lang))
            return lang;

        // Paragraph style chain (paragraph and character styles)
        string? fromStyles = ResolveLangFromStyles(p.ParagraphProperties?.ParagraphStyleId?.Val?.Value, StyleValues.Paragraph);
        if (!string.IsNullOrEmpty(fromStyles))
            return fromStyles;

        var runStyleId = r.RunProperties?.RunStyle?.Val?.Value;
        fromStyles = ResolveLangFromStyles(runStyleId, StyleValues.Character);
        if (!string.IsNullOrEmpty(fromStyles))
            return fromStyles;

        // Document defaults
        return _docDefaultRunProps?.Languages?.Val?.Value;
    }

    public string? GetDefaultLanguage()
    {
        return _docDefaultRunProps?.Languages?.Val?.Value;
    }

    public string? ResolveParagraphLanguage(Paragraph p)
    {
        // Highest precedence: paragraph mark run properties language
        var lang = p.ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>()
            ?.GetFirstChild<Languages>()?.Val?.Value;
        if (!string.IsNullOrEmpty(lang))
            return lang;

        // Paragraph style chain (paragraph and character styles)
        string? fromStyles = ResolveLangFromStyles(p.ParagraphProperties?.ParagraphStyleId?.Val?.Value, StyleValues.Paragraph);
        if (!string.IsNullOrEmpty(fromStyles))
            return fromStyles;

        // Document defaults
        return _docDefaultRunProps?.Languages?.Val?.Value;
    }

    private string? ResolveLangFromStyles(string? styleId, StyleValues preferredType)
    {
        foreach (var style in EnumerateStyleChain(styleId, preferredType))
        {
            var lang = style.StyleRunProperties?.Languages?.Val?.Value;
            if (lang == null)
            {
                var rp = style.StyleParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>();
                lang = rp?.GetFirstChild<Languages>()?.Val?.Value;
            }
            if (!string.IsNullOrEmpty(lang))
                return lang;
        }

        return null;
    }

    private void ApplyParagraphStyleChainRunProps(string? styleId, ref DxpEffectiveRunStyleBuilder acc)
    {
        foreach (var style in EnumerateStyleChain(styleId, StyleValues.Paragraph).Reverse())
        {
            DxpEffectiveRunStyleBuilder.ApplyStyleRunProperties(style.StyleRunProperties, ResolveThemeFont, ref acc);
            var rp = style.StyleParagraphProperties?.GetFirstChild<RunProperties>();
            DxpEffectiveRunStyleBuilder.ApplyRunProperties(rp, ResolveThemeFont, ref acc);
        }
    }

    private void ApplyCharacterStyleChainRunProps(string? styleId, ref DxpEffectiveRunStyleBuilder acc)
    {
        var inherited = acc;
        bool? bold = null;
        bool? italic = null;
        bool? strike = null;
        foreach (var style in EnumerateStyleChain(styleId, StyleValues.Character).Reverse())
        {
            var properties = style.StyleRunProperties;
            DxpEffectiveRunStyleBuilder.ApplyStyleRunProperties(properties, ResolveThemeFont, ref acc);
            if (properties?.Bold is { } boldProperty)
                bold = boldProperty.Val?.Value != false;
            if (properties?.Italic is { } italicProperty)
                italic = italicProperty.Val?.Value != false;
            if (properties?.Strike is { } strikeProperty)
                strike = strikeProperty.Val?.Value != false;
        }

        // A basedOn chain resolves to one value at the character-style level.
        // A true toggle then reverses the paragraph-level value once; false leaves it unchanged.
        if (bold == true) acc.Bold = !(inherited.Bold ?? false);
        else if (bold == false) acc.Bold = inherited.Bold;
        if (italic == true) acc.Italic = !(inherited.Italic ?? false);
        else if (italic == false) acc.Italic = inherited.Italic;
        if (strike == true) acc.Strike = !(inherited.Strike ?? false);
        else if (strike == false) acc.Strike = inherited.Strike;
    }

    private IEnumerable<Style> EnumerateStyleChain(string? styleId, StyleValues preferredType)
    {
        // Walk basedOn chain, starting from styleId, stopping on cycles or missing.
        if (string.IsNullOrEmpty(styleId))
            yield break;

        var seen = new HashSet<(string Id, StyleValues? Type)>(StyleLookupKeyComparer.Instance);

        var current = styleId;
        while (!string.IsNullOrEmpty(current))
        {
            if (!TryGetStyle(current!, preferredType, out var style))
                yield break;

            var resolvedKey = (current!, style.Type?.Value);
            if (!seen.Add(resolvedKey))
                yield break;

            yield return style;

            current = style.BasedOn?.Val?.Value;
        }
    }


    public int? GetOutlineLevel(Paragraph p)
    {
        // Direct formatting on the paragraph (highest precedence)
        var direct = p.ParagraphProperties?.OutlineLevel?.Val?.Value;
        if (direct != null)
            return direct; // 0-based

        // From style chain
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph)) // Style objects
        {
            var lvl = s.StyleParagraphProperties?.OutlineLevel?.Val?.Value;
            if (lvl != null)
                return lvl;
        }
        return null;
    }

    public JustificationValues? GetJustification(Paragraph p)
    {
        // Direct formatting on the paragraph (highest precedence)
        var direct = p.ParagraphProperties?.Justification?.Val?.Value;
        if (direct != null)
            return direct;

        // From style chain
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var jc = s.StyleParagraphProperties?.Justification?.Val?.Value;
            if (jc != null)
                return jc;
        }

        // Document defaults
        return _docDefaultParaProps?.Justification?.Val?.Value;
    }

    public ParagraphBorders? GetParagraphBorders(Paragraph p)
    {
        var direct = p.ParagraphProperties?.ParagraphBorders;

        // Resolve per-side, so partially-defined borders in styles/base styles still apply.
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;

        TopBorder? top = ResolveBorderSide(direct, pStyleId, b => b.TopBorder);
        RightBorder? right = ResolveBorderSide(direct, pStyleId, b => b.RightBorder);
        BottomBorder? bottom = ResolveBorderSide(direct, pStyleId, b => b.BottomBorder);
        LeftBorder? left = ResolveBorderSide(direct, pStyleId, b => b.LeftBorder);

        if (top == null && right == null && bottom == null && left == null)
            return null;

        return new ParagraphBorders {
            TopBorder = top,
            RightBorder = right,
            BottomBorder = bottom,
            LeftBorder = left
        };
    }

    public Shading? GetParagraphShading(Paragraph p)
    {
        var direct = p.ParagraphProperties?.Shading;
        if (direct != null)
            return direct;

        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var shd = s.StyleParagraphProperties?.Shading;
            if (shd != null)
                return shd;
        }

        var defaults = _docDefaultParaProps?.Shading;
        return defaults;
    }

    public Tabs? GetParagraphTabs(Paragraph p)
    {
        var direct = p.ParagraphProperties?.Tabs;
        if (direct != null)
            return direct;

        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var tabs = s.StyleParagraphProperties?.Tabs;
            if (tabs != null)
                return tabs;
        }

        return _docDefaultParaProps?.Tabs;
    }

    public SpacingBetweenLines? GetParagraphSpacing(Paragraph p)
    {
        var direct = p.ParagraphProperties?.SpacingBetweenLines;
        if (direct != null)
            return direct;

        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var spacing = s.StyleParagraphProperties?.SpacingBetweenLines;
            if (spacing != null)
                return spacing;
        }

        // Do not apply document defaults here; most output already has sensible CSS defaults and
        // surfacing doc defaults would introduce pervasive wrappers in "plain" visitors.
        return null;
    }

    public SpacingBetweenLines? GetEffectiveParagraphSpacing(Paragraph p)
    {
        var direct = p.ParagraphProperties?.SpacingBetweenLines;
        SpacingBetweenLines? effective = direct == null ? null : (SpacingBetweenLines)direct.CloneNode(true);
        var beforeAutoDefined = direct?.Before != null || direct?.BeforeAutoSpacing != null;
        var afterAutoDefined = direct?.After != null || direct?.AfterAutoSpacing != null;
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var spacing = s.StyleParagraphProperties?.SpacingBetweenLines;
            if (spacing == null) continue;
            effective ??= new SpacingBetweenLines();
            effective.Before ??= spacing.Before;
            effective.After ??= spacing.After;
            effective.Line ??= spacing.Line;
            effective.LineRule ??= spacing.LineRule;
            if (!beforeAutoDefined)
            {
                effective.BeforeAutoSpacing = spacing.BeforeAutoSpacing;
                beforeAutoDefined = spacing.Before != null || spacing.BeforeAutoSpacing != null;
            }
            if (!afterAutoDefined)
            {
                effective.AfterAutoSpacing = spacing.AfterAutoSpacing;
                afterAutoDefined = spacing.After != null || spacing.AfterAutoSpacing != null;
            }
        }

        return effective;
    }

    public bool GetContextualSpacing(Paragraph p)
    {
        var direct = p.ParagraphProperties?.ContextualSpacing;
        if (direct != null)
            return direct.Val == null || direct.Val.Value;

        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var cs = s.StyleParagraphProperties?.ContextualSpacing;
            if (cs != null)
                return cs.Val == null || cs.Val.Value;
        }

        return false;
    }

    private TBorder? ResolveBorderSide<TBorder>(
        ParagraphBorders? direct,
        string? pStyleId,
        Func<ParagraphBorders, TBorder?> selector)
        where TBorder : OpenXmlElement
    {
        var directSide = direct != null ? selector(direct) : null;
        if (directSide != null)
            return (TBorder)directSide.CloneNode(true);

        foreach (var s in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph))
        {
            var b = s.StyleParagraphProperties?.ParagraphBorders;
            if (b == null)
                continue;

            var side = selector(b);
            if (side != null)
                return (TBorder)side.CloneNode(true);
        }

        var def = _docDefaultParaProps?.ParagraphBorders;
        var defSide = def != null ? selector(def) : null;
        return defSide != null ? (TBorder)defSide.CloneNode(true) : null;
    }

    // helper: raw style chain (same logic as EnumerateStyleChain)
    private IEnumerable<Style> EnumerateStyleChainRaw(string? styleId, StyleValues preferredType)
    {
        if (string.IsNullOrEmpty(styleId))
            yield break;
        var seen = new HashSet<(string Id, StyleValues? Type)>(StyleLookupKeyComparer.Instance);
        var current = styleId;

        while (!string.IsNullOrEmpty(current))
        {
            if (!TryGetStyle(current!, preferredType, out var style))
                yield break;

            var resolvedKey = (current!, style.Type?.Value);
            if (!seen.Add(resolvedKey))
                yield break;
            yield return style;
            current = style.BasedOn?.Val?.Value;
        }
    }

    public int? GetHeadingLevel(Paragraph p)
    {
        // OutlineLvl is 0-based; convert to 1-based heading level
        var outline = GetOutlineLevel(p);
        if (outline is >= 0 and <= 8)
            return outline.Value + 2; // shift by 1 so Title can stay at level 1

        // Fallback: name/id heuristics
        var pStyleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        return GetHeadingLevelFromStyleChain(pStyleId);
    }

    public static int? TryGetHeadingLevelFromStyleNameOrId(DxpStyleInfo s)
    {
        // StyleName examples: "Heading 1", "Heading 2"
        // StyleId examples: "Heading1", "Heading2"
        static int? ParseLevel(string? x)
        {
            if (string.IsNullOrWhiteSpace(x))
                return null;

            x = x?.Trim();

            if (string.IsNullOrWhiteSpace(x))
                return null;

            if (x!.Equals(DxpWordBuiltInStyleId.wdStyleTitle, StringComparison.OrdinalIgnoreCase))
                return 1;

            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading1, StringComparison.OrdinalIgnoreCase))
                return 2;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading2, StringComparison.OrdinalIgnoreCase))
                return 3;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading3, StringComparison.OrdinalIgnoreCase))
                return 4;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading4, StringComparison.OrdinalIgnoreCase))
                return 5;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading5, StringComparison.OrdinalIgnoreCase))
                return 6;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading6, StringComparison.OrdinalIgnoreCase))
                return 7;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading7, StringComparison.OrdinalIgnoreCase))
                return 8;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading8, StringComparison.OrdinalIgnoreCase))
                return 9;
            if (x.Equals(DxpWordBuiltInStyleId.wdStyleHeading9, StringComparison.OrdinalIgnoreCase))
                return 10;

            if (x.StartsWith("Heading ", StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(x.Substring("Heading ".Length), out var n1))
                return n1 + 1;

            if (x.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(x.Substring("Heading".Length), out var n2))
                return n2 + 1;

            return null;
        }

        return ParseLevel(s.Name) ?? ParseLevel(s.StyleId);
    }

    public int? GetHeadingLevelFromStyleChain(string? pStyleId)
    {
        foreach (var s in GetStyleChain(pStyleId, StyleValues.Paragraph))
        {
            var lvl = TryGetHeadingLevelFromStyleNameOrId(s);
            if (lvl is >= 1 and <= 9)
                return lvl;
        }
        return null;
    }

    public DxpStyleEffectiveRunStyle GetDefaultRunStyle()
    {
        var acc = DxpEffectiveRunStyleBuilder.FromDefaults(_docDefaultRunProps, ResolveThemeFont);
        ApplyParagraphStyleChainRunProps(DxpWordBuiltInStyleId.wdStyleNormal, ref acc);
        return acc.ToImmutable();
    }

    public DxpStyleEffectiveNumPr? ResolveEffectiveNumPr(Paragraph p)
    {
        // Imported style/list ownership affects membership only; layout uses the source.
        if (_numberingStyleResolver != null) return _numberingStyleResolver.ResolveEffectiveNumPr(p);
        // Resolve individual properties through direct formatting and the style
        // chain. A direct numId need not have a direct level, and vice versa.
        var markerProperties = DxpNumberingResolver.NormalizeParagraphNumberingProperties(p);
        var directNp = markerProperties?.NumberingProperties;
        int? numId = directNp?.NumberingId?.Val?.Value;
        if (numId == 0)
            return null;
        var pStyleId = markerProperties?.ParagraphStyleId?.Val?.Value;
        if (string.IsNullOrEmpty(pStyleId))
            pStyleId = _styles?.Elements<Style>().FirstOrDefault(style =>
                style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true)?.StyleId?.Value;
        int? ilvl = directNp?.NumberingLevelReference?.Val?.Value;

        foreach (var style in EnumerateStyleChainRaw(pStyleId, StyleValues.Paragraph)) // direct -> parent -> ...
        {
            var np = style.StyleParagraphProperties?.NumberingProperties;
            if (np == null)
                continue;

            var sid = np.NumberingId?.Val?.Value;
            if (sid != null && numId == null)
            {
                // If a style explicitly sets numId=0, treat as "no numbering" too.
                if (sid.Value == 0)
                    return null;

                numId = sid.Value;
            }

            if (ilvl == null)
                ilvl = np.NumberingLevelReference?.Val?.Value;

            if (numId != null && ilvl != null)
                break;
        }

        if (numId == null || numId.Value == 0)
            return null;

        return new DxpStyleEffectiveNumPr(numId.Value, ilvl ?? 0);
    }
}

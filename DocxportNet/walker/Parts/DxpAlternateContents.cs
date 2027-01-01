using DocumentFormat.OpenXml;

namespace DocxportNet.Walker.Parts;

public class DxpAlternateContents
{
    internal static OpenXmlElement? SelectBranch(AlternateContent alternate,
        Func<AlternateContentChoice, bool> acceptChoice) =>
        (OpenXmlElement?)alternate.Elements<AlternateContentChoice>().FirstOrDefault(acceptChoice) ??
        alternate.Elements<AlternateContentFallback>().FirstOrDefault();

    internal static IEnumerable<T> SelectedDescendants<T>(OpenXmlElement container,
        Func<AlternateContentChoice, bool> acceptChoice) where T : OpenXmlElement
    {
        if (container is AlternateContent alternate)
        {
            var selected = SelectBranch(alternate, acceptChoice);
            if (selected != null)
                foreach (var descendant in SelectedDescendants<T>(selected, acceptChoice))
                    yield return descendant;
            yield break;
        }

        foreach (var child in container.ChildElements)
        {
            if (child is T match)
                yield return match;
            foreach (var descendant in SelectedDescendants<T>(child, acceptChoice))
                yield return descendant;
        }
    }

    // Helper: split the whitespace-delimited Requires value into prefixes.
    public static IReadOnlyList<string> GetRequiredPrefixes(AlternateContentChoice ch)
    {
        string? val = ch.Requires?.Value; // <-- correct source for mc:Requires
        if (string.IsNullOrWhiteSpace(val))
            return [];

        char[]? NullSeparator = null!;
        return val!.Split(NullSeparator, StringSplitOptions.RemoveEmptyEntries);
    }

}

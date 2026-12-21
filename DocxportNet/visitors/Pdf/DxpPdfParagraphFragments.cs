using DocumentFormat.OpenXml.Wordprocessing;
using MigraDocParagraph = MigraDoc.DocumentObjectModel.Paragraph;

namespace DocxportNet.Visitors.Pdf;

internal sealed class DxpPdfParagraphFragments
{
    internal sealed record Fragment(Paragraph Source, MigraDocParagraph Root, int RenderedTextStart,
        int Index, bool StyleRefCandidate);
    private sealed record CloneIdentity(Fragment Fragment, object Scope);

    private readonly Dictionary<MigraDocParagraph, Fragment> _fragments = new();
    private object _scope = new();

    internal void Clear()
    {
        _fragments.Clear();
        _scope = new();
    }

    internal void RegisterSource(MigraDocParagraph paragraph, Paragraph source, bool styleRefCandidate)
    {
        var fragment = new Fragment(source, paragraph, 0, 0, styleRefCandidate);
        _fragments.Add(paragraph, fragment);
        paragraph.Tag = new CloneIdentity(fragment, _scope);
    }

    internal void RegisterContinuation(MigraDocParagraph current, MigraDocParagraph next, int textLength)
    {
        if (!TryGet(current, out var previous)) return;
        var fragment = previous with
        {
            RenderedTextStart = previous.RenderedTextStart + textLength,
            Index = previous.Index + 1
        };
        _fragments.Add(next, fragment);
        next.Tag = new CloneIdentity(fragment, _scope);
    }

    internal bool TryGet(MigraDocParagraph paragraph, out Fragment fragment)
    {
        if (_fragments.TryGetValue(paragraph, out fragment!)) return true;
        if (paragraph.Tag is CloneIdentity identity && ReferenceEquals(identity.Scope, _scope))
        {
            fragment = identity.Fragment;
            return true;
        }
        fragment = null!;
        return false;
    }

    internal MigraDocParagraph RootOf(MigraDocParagraph paragraph)
        => TryGet(paragraph, out var fragment) ? fragment.Root : paragraph;

    internal bool HasInheritedFlag(HashSet<MigraDocParagraph> flags, MigraDocParagraph paragraph)
        => flags.Contains(paragraph) || flags.Contains(RootOf(paragraph));

    internal bool TryGetInheritedValue<T>(Dictionary<MigraDocParagraph, T> values,
        MigraDocParagraph paragraph, out T value)
        => values.TryGetValue(paragraph, out value!) || values.TryGetValue(RootOf(paragraph), out value!);
}

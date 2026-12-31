using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxportNet.API;
using DocxportNet.Core;
using DocxportNet.Fields.Eval;
using DocxportNet.Walker.Parts;
using DocxportNet.Walker.State;

namespace DocxportNet.Walker.Context;

internal interface IDxpMutableDocumentContext
{
    DxpStyleTracker StyleTracker { get; }
    DxpIParagraphContext CurrentParagraph { get; set; }
    DxpIRunContext? CurrentRun { get; set; }
    DxpIRubyContext? CurrentRuby { get; set; }
    DxpISmartTagContext? CurrentSmartTag { get; set; }
    DxpICustomXmlContext? CurrentCustomXml { get; set; }
    DxpISdtContext? CurrentSdt { get; set; }
    DxpIFootnoteContext CurrentFootnote { get; set; }
    DxpITableContext? CurrentTable { get; set; }
    DxpITableRowContext? CurrentTableRow { get; set; }
    DxpITableCellContext? CurrentTableCell { get; set; }
    DxpTableModel? CurrentTableModel { get; set; }
    OpenXmlPart? CurrentPart { get; set; }
    DxpISectionContext CurrentSection { get; set; }
    IDisposable PushRun(Run r, DxpStyleEffectiveRunStyle style, string? language, out DxpRunContext ctx);
    IDisposable PushRuby(Ruby ruby, RubyProperties? properties, out DxpRubyContext ctx);
    IDisposable PushSmartTag(OpenXmlUnknownElement smart, string elementName, string elementUri, IReadOnlyList<CustomXmlAttribute> attrs, out DxpSmartTagContext ctx);
    IDisposable PushSdt(SdtElement sdt, SdtProperties? properties, SdtEndCharProperties? endCharProperties, out DxpSdtContext ctx);
    IDisposable PushCustomXml(OpenXmlElement element, CustomXmlProperties? properties, out DxpCustomXmlContext ctx);
    IDisposable PushFootnote(long id, int index, out DxpFootnoteContext ctx);
    IDisposable PushChangeScope(bool keepAccept, bool keepReject, DxpChangeInfo changeInfo);
    IDisposable PushCurrentPart(OpenXmlPart? part);
    DxpSectionContext EnterSection(SectionProperties sp, SectionLayout layout);
}

public class DxpDocumentContext : DxpIDocumentContext, IDxpMutableDocumentContext
{
    internal bool ResetStyleBeforeHyperlink { get; set; }
    private sealed record DxpEditState(bool KeepAccept, bool KeepReject, DxpChangeInfo ChangeInfo);

    public DxpFieldFrameContext CurrentFields { get; }
    public MainDocumentPart? MainDocumentPart { get; internal set; }
    internal DxpNumberingResolver NumberingResolver { get; }
    public DxpStyleTracker StyleTracker { get; } = new DxpStyleTracker();
    public DxpComments Comments { get; } = new DxpComments();
    public DxpDrawings Drawings { get; } = new DxpDrawings();
    public DxpTables Tables { get; } = new DxpTables();
    internal DxpTableStyleResolver TableStyleResolver { get; }
    public DxpFootnotes Footnotes { get; } = new DxpFootnotes();
    public DocxEndnotes Endnotes { get; } = new DocxEndnotes();
    internal Dictionary<long, int> EndnoteReferenceOrder { get; } = new();
    public DxpLists AcceptLists { get; } = new DxpLists();
    public DxpLists RejectLists { get; } = new DxpLists();
    public HashSet<string> ReferencedBookmarkAnchors { get; } = new HashSet<string>(StringComparer.Ordinal);
    public DxpIStyleResolver Styles { get; }
    public DocumentBackground? Background { get; }
    public DxpStyleEffectiveRunStyle DefaultRunStyle { get; }
    private Settings? _documentSettings;
    public Settings? DocumentSettings
    {
        get => _documentSettings;
        internal set
        {
            _documentSettings = value;
            var setting = value?.Descendants<CompatibilitySetting>().FirstOrDefault(candidate =>
                candidate.Name?.Value == CompatSettingNameValues.CompatibilityMode &&
                candidate.Uri?.Value == "http://schemas.microsoft.com/office/word");
            CompatibilityMode = int.TryParse(setting?.Val?.Value, out var mode) && mode > 0 ? mode : 12;
        }
    }
    public int CompatibilityMode { get; private set; } = 12;
    public IPackageProperties? CoreProperties { get; internal set; }
    public IReadOnlyList<CustomFileProperty>? CustomProperties { get; internal set; }
    public Properties? ExtendedProperties { get; internal set; }
    public OpenXmlPart? CurrentPart { get; internal set; }
    OpenXmlPart? IDxpMutableDocumentContext.CurrentPart {
        get => CurrentPart;
        set => CurrentPart = value;
    }
    private readonly DxpEditState _defaultEditState;
    private readonly Stack<DxpEditState> _editStateStack = new();
    public bool KeepAccept => (_editStateStack.Count == 0 ? _defaultEditState : _editStateStack.Peek()).KeepAccept;
    public bool KeepReject => (_editStateStack.Count == 0 ? _defaultEditState : _editStateStack.Peek()).KeepReject;
    public DxpChangeInfo CurrentChangeInfo => (_editStateStack.Count == 0 ? _defaultEditState : _editStateStack.Peek()).ChangeInfo;
    public DxpParagraphContext CurrentParagraph { get; internal set; } = DxpParagraphContext.INVALID;
    DxpIParagraphContext DxpIDocumentContext.CurrentParagraph => CurrentParagraph;
    DxpIParagraphContext IDxpMutableDocumentContext.CurrentParagraph {
        get => CurrentParagraph;
        set => CurrentParagraph = value as DxpParagraphContext ?? DxpParagraphContext.INVALID;
    }
    public DxpRubyContext? CurrentRuby { get; internal set; }
    DxpIRubyContext? DxpIDocumentContext.CurrentRuby => CurrentRuby;
    DxpIRubyContext? IDxpMutableDocumentContext.CurrentRuby {
        get => CurrentRuby;
        set => CurrentRuby = value as DxpRubyContext;
    }
    public DxpSmartTagContext? CurrentSmartTag { get; internal set; }
    DxpISmartTagContext? DxpIDocumentContext.CurrentSmartTag => CurrentSmartTag;
    DxpISmartTagContext? IDxpMutableDocumentContext.CurrentSmartTag {
        get => CurrentSmartTag;
        set => CurrentSmartTag = value as DxpSmartTagContext;
    }
    public DxpCustomXmlContext? CurrentCustomXml { get; internal set; }
    DxpICustomXmlContext? DxpIDocumentContext.CurrentCustomXml => CurrentCustomXml;
    DxpICustomXmlContext? IDxpMutableDocumentContext.CurrentCustomXml {
        get => CurrentCustomXml;
        set => CurrentCustomXml = value as DxpCustomXmlContext;
    }
    public DxpSdtContext? CurrentSdt { get; internal set; }
    DxpISdtContext? DxpIDocumentContext.CurrentSdt => CurrentSdt;
    DxpISdtContext? IDxpMutableDocumentContext.CurrentSdt {
        get => CurrentSdt;
        set => CurrentSdt = value as DxpSdtContext;
    }
    public DxpRunContext? CurrentRun { get; internal set; }
    DxpIRunContext? DxpIDocumentContext.CurrentRun => CurrentRun;
    DxpIRunContext? IDxpMutableDocumentContext.CurrentRun {
        get => CurrentRun;
        set => CurrentRun = value as DxpRunContext;
    }
    public DxpITableContext? CurrentTable { get; internal set; }
    DxpITableContext? DxpIDocumentContext.CurrentTable => CurrentTable;
    DxpITableContext? IDxpMutableDocumentContext.CurrentTable {
        get => CurrentTable;
        set => CurrentTable = value;
    }
    public DxpITableRowContext? CurrentTableRow { get; internal set; }
    DxpITableRowContext? DxpIDocumentContext.CurrentTableRow => CurrentTableRow;
    DxpITableRowContext? IDxpMutableDocumentContext.CurrentTableRow {
        get => CurrentTableRow;
        set => CurrentTableRow = value;
    }
    public DxpITableCellContext? CurrentTableCell { get; internal set; }
    DxpITableCellContext? DxpIDocumentContext.CurrentTableCell => CurrentTableCell;
    DxpITableCellContext? IDxpMutableDocumentContext.CurrentTableCell {
        get => CurrentTableCell;
        set => CurrentTableCell = value;
    }
    public DxpTableModel? CurrentTableModel { get; internal set; }
    DxpTableModel? DxpIDocumentContext.CurrentTableModel => CurrentTableModel;
    DxpTableModel? IDxpMutableDocumentContext.CurrentTableModel {
        get => CurrentTableModel;
        set => CurrentTableModel = value;
    }
    public DxpFootnoteContext CurrentFootnote { get; internal set; } = DxpFootnoteContext.INVALID;
    DxpIFootnoteContext IDxpMutableDocumentContext.CurrentFootnote {
        get => CurrentFootnote;
        set => CurrentFootnote = value as DxpFootnoteContext ?? DxpFootnoteContext.INVALID;
    }
    public DxpSectionContext CurrentSection { get; internal set; } = DxpSectionContext.INVALID;
    DxpISectionContext DxpIDocumentContext.CurrentSection => CurrentSection;
    DxpISectionContext IDxpMutableDocumentContext.CurrentSection {
        get => CurrentSection;
        set => CurrentSection = value as DxpSectionContext ?? DxpSectionContext.INVALID;
    }

    public DxpDocumentProperties DocumentProperties { get; internal set; }
    public DxpDocumentIndex DocumentIndex { get; }

    public DxpWalker Walker { get; internal set; }

    public DxpDocumentContext(DxpWalker walker, WordprocessingDocument doc)
    {
        Walker = walker;
		CurrentFields = new();
        NumberingResolver = new DxpNumberingResolver(doc);
        TableStyleResolver = new DxpTableStyleResolver(doc);
        ReferencedBookmarkAnchors = CollectReferencedAnchors(doc);
        var mainPart = doc.MainDocumentPart;
        if (mainPart != null)
        {
            MainDocumentPart = mainPart;
            CurrentPart = mainPart;
            Footnotes.Init(mainPart);
            Endnotes.Init(mainPart);
            Comments.Init(mainPart);
            Background = mainPart.Document?.DocumentBackground;
        }
        else
        {
            Comments.Init(null);
        }
        AcceptLists.Init(doc);
        RejectLists.Init(doc);
        Styles = new DxpStyleResolver(doc, walker.Logger);
        DefaultRunStyle = Styles.GetDefaultRunStyle();
        DocumentProperties = new(null, null, null);
        DocumentIndex = DxpDocumentIndexBuilder.Build(doc, (DxpStyleResolver)Styles);

        CoreProperties = doc.PackageProperties;
        _defaultEditState = new DxpEditState(
            KeepAccept: true,
            KeepReject: true,
            ChangeInfo: new DxpChangeInfo(CoreProperties?.LastModifiedBy, CoreProperties?.Modified));
    }

    public DxpParagraphContext CreateParagraphContext(Paragraph p, bool advanceAccept = true, bool advanceReject = true)
    {
        DxpMarker acceptMarker = advanceAccept ? AcceptLists.MaterializeMarker(p, Styles) : new DxpMarker(null, null, null);
        DxpMarker rejectMarker = advanceReject ? RejectLists.MaterializeMarker(p, Styles) : new DxpMarker(null, null, null);
        DxpStyleEffectiveIndentTwips indent = AcceptLists.GetIndentation(p, Styles);
        var computed = DxpParagraphStyleComputer.ComputeParagraphStyle(p, indent, this);

        // Word treats consecutive paragraphs with identical borders as a single bordered block:
        // - top border shows only on the first paragraph in the block
        // - bottom border shows only on the last paragraph in the block
        // This avoids "double" borders between adjacent paragraphs.
        if (computed.Borders != null && Styles is DxpStyleResolver resolver)
        {
            var prev = p.PreviousSibling<Paragraph>();
            var next = p.NextSibling<Paragraph>();

            var prevBorders = prev != null ? DxpParagraphStyleComputer.ComputeBorders(resolver.GetParagraphBorders(prev)) : null;
            var nextBorders = next != null ? DxpParagraphStyleComputer.ComputeBorders(resolver.GetParagraphBorders(next)) : null;

            bool suppressTop = computed.Borders.Top != null && prevBorders?.Top != null && computed.Borders.Top == prevBorders.Top;
            bool suppressBottom = computed.Borders.Bottom != null && nextBorders?.Bottom != null && computed.Borders.Bottom == nextBorders.Bottom;

            if (suppressTop || suppressBottom)
            {
                computed = computed with {
                    Borders = new DxpComputedBoxBorders(
                        Top: suppressTop ? null : computed.Borders.Top,
                        Right: computed.Borders.Right,
                        Bottom: suppressBottom ? null : computed.Borders.Bottom,
                        Left: computed.Borders.Left
                    )
                };
            }
        }

        if (Styles is DxpStyleResolver styleResolver)
        {
            var prev = p.PreviousSibling<Paragraph>();
            var next = p.NextSibling<Paragraph>();
            var styleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;

            if (!string.IsNullOrEmpty(styleId))
            {
                var contextual = styleResolver.GetContextualSpacing(p);

                if (prev != null && prev.ParagraphProperties?.SectionProperties == null)
                {
                    var prevStyleId = prev.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
                    if (string.Equals(styleId, prevStyleId, StringComparison.Ordinal))
                    {
                        var prevCtx = styleResolver.GetContextualSpacing(prev);
                        var zeroSpacedEmptyMark = prev.InnerText.Length == 0 &&
                            prev.ParagraphProperties?.SpacingBetweenLines?.After?.Value == "0";
                        if ((contextual || prevCtx) &&
                            !(zeroSpacedEmptyMark && !contextual))
                            computed = computed with { MarginTopPt = 0.0 };
                    }
                }

                if (next != null && p.ParagraphProperties?.SectionProperties == null)
                {
                    var nextStyleId = next.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
                    if (string.Equals(styleId, nextStyleId, StringComparison.Ordinal))
                    {
                        if (contextual)
                            computed = computed with { MarginBottomPt = 0.0 };
                    }
                }
            }
        }

        var layout = DxpParagraphLayoutComputer.ComputeLayout(p, this);
        return new DxpParagraphContext(acceptMarker, rejectMarker, indent, p.ParagraphProperties, computed, layout);
    }

    public IDisposable PushParagraph(Paragraph p, out DxpParagraphContext ctx, bool advanceAccept = true, bool advanceReject = true)
    {
        var prev = CurrentParagraph;
        DxpParagraphContext paragraphContext = CreateParagraphContext(p, advanceAccept, advanceReject);
        ctx = paragraphContext;
        CurrentParagraph = paragraphContext;
        return DxpDisposable.Create(() => CurrentParagraph = prev);
    }

    public IDisposable PushRun(Run r, DxpStyleEffectiveRunStyle style, string? language, out DxpRunContext ctx)
    {
        var prev = CurrentRun;
        var runCtx = new DxpRunContext(r, r.RunProperties, style, language);
        ctx = runCtx;
        CurrentRun = runCtx;
        return DxpDisposable.Create(() => CurrentRun = prev);
    }

    public IDisposable PushRuby(Ruby ruby, RubyProperties? properties, out DxpRubyContext ctx)
    {
        var prev = CurrentRuby;
        var rubyCtx = new DxpRubyContext(ruby, properties);
        ctx = rubyCtx;
        CurrentRuby = rubyCtx;
        return DxpDisposable.Create(() => CurrentRuby = prev);
    }

    public IDisposable PushSmartTag(OpenXmlUnknownElement smart, string elementName, string elementUri, IReadOnlyList<CustomXmlAttribute> attrs, out DxpSmartTagContext ctx)
    {
        var prev = CurrentSmartTag;
        var smartCtx = new DxpSmartTagContext(smart, elementName, elementUri, attrs);
        ctx = smartCtx;
        CurrentSmartTag = smartCtx;
        return DxpDisposable.Create(() => CurrentSmartTag = prev);
    }

    public IDisposable PushSdt(SdtElement sdt, SdtProperties? properties, SdtEndCharProperties? endCharProperties, out DxpSdtContext ctx)
    {
        var prev = CurrentSdt;
        var sdtCtx = new DxpSdtContext(sdt, properties, endCharProperties);
        ctx = sdtCtx;
        CurrentSdt = sdtCtx;
        return DxpDisposable.Create(() => CurrentSdt = prev);
    }

    public IDisposable PushCustomXml(OpenXmlElement element, CustomXmlProperties? properties, out DxpCustomXmlContext ctx)
    {
        var prev = CurrentCustomXml;
        var cCtx = new DxpCustomXmlContext(element, properties);
        ctx = cCtx;
        CurrentCustomXml = cCtx;
        return DxpDisposable.Create(() => CurrentCustomXml = prev);
    }

    public IDisposable PushFootnote(long id, int index, out DxpFootnoteContext ctx)
    {
        var prev = CurrentFootnote;
        DxpFootnoteContext footnoteContext = CreateFootnoteContext(id, index);
        ctx = footnoteContext;
        CurrentFootnote = footnoteContext;
        return DxpDisposable.Create(() => CurrentFootnote = prev);
    }

    private static DxpFootnoteContext CreateFootnoteContext(long id, int index)
    {
        return new DxpFootnoteContext(id, index);
    }

    public DxpSectionContext EnterSection(SectionProperties sp, SectionLayout layout)
    {
        DxpSectionContext ctx = new(sp, layout, BuildDxpSectionLayout(layout));
        CurrentSection = ctx;
        return ctx;
    }

    DxpSectionContext IDxpMutableDocumentContext.EnterSection(SectionProperties sp, SectionLayout layout) =>
        EnterSection(sp, layout);

    internal static DxpSectionLayout BuildDxpSectionLayout(SectionLayout layout)
    {
        var result = new DxpSectionLayout();

        var pg = layout.PageSize;
        if (pg?.Width != null && pg.Height != null)
        {
            result.PageWidth = new DxpTwipValue(DxpMeasurement.Parse(pg.Width.ToString()).Twips);
            result.PageHeight = new DxpTwipValue(DxpMeasurement.Parse(pg.Height.ToString()).Twips);
        }

        var margin = layout.PageMargin;
        if (margin != null)
        {
            if (margin.Left != null)
                result.MarginLeft = new DxpTwipValue(DxpMeasurement.Parse(margin.Left.ToString()).Twips);
            if (margin.Right != null)
                result.MarginRight = new DxpTwipValue(DxpMeasurement.Parse(margin.Right.ToString()).Twips);
            if (margin.Top != null)
                result.MarginTop = new DxpTwipValue(DxpMeasurement.Parse(margin.Top.ToString()).Twips);
            if (margin.Bottom != null)
                result.MarginBottom = new DxpTwipValue(DxpMeasurement.Parse(margin.Bottom.ToString()).Twips);
            if (margin.Header != null)
                result.MarginHeader = new DxpTwipValue(DxpMeasurement.Parse(margin.Header.ToString()).Twips);
            if (margin.Footer != null)
                result.MarginFooter = new DxpTwipValue(DxpMeasurement.Parse(margin.Footer.ToString()).Twips);
            if (margin.Gutter != null)
                result.MarginGutter = new DxpTwipValue(DxpMeasurement.Parse(margin.Gutter.ToString()).Twips);
        }

        var cols = layout.Columns;
        if (cols != null)
        {
            IList<OpenXmlAttribute> attrs = cols.GetAttributes();
            OpenXmlAttribute numAttr = attrs.FirstOrDefault(a => string.Equals(a.LocalName, "num", StringComparison.OrdinalIgnoreCase));
            if (!string.IsNullOrEmpty(numAttr.Value) && int.TryParse(numAttr.Value, out int numCols))
                result.ColumnCount = numCols;

            OpenXmlAttribute spaceAttr = attrs.FirstOrDefault(a => string.Equals(a.LocalName, "space", StringComparison.OrdinalIgnoreCase));
            if (DxpMeasurement.TryParse(spaceAttr.Value, out var columnSpace))
                result.ColumnSpace = new DxpTwipValue(columnSpace.Twips);
        }

        return result;
    }

    private static HashSet<string> CollectReferencedAnchors(WordprocessingDocument doc)
    {
        static IEnumerable<OpenXmlPartRootElement> Roots(MainDocumentPart main)
        {
            if (main.Document is not null)
                yield return main.Document;

            foreach (var h in main.HeaderParts)
                if (h.Header is not null)
                    yield return h.Header;

            foreach (var f in main.FooterParts)
                if (f.Footer is not null)
                    yield return f.Footer;

            if (main.FootnotesPart?.Footnotes is not null)
                yield return main.FootnotesPart.Footnotes;
            if (main.EndnotesPart?.Endnotes is not null)
                yield return main.EndnotesPart.Endnotes;
        }

        var main = doc.MainDocumentPart;
        var set = new HashSet<string>(StringComparer.Ordinal);
        if (main is null)
            return set;

        foreach (var root in Roots(main))
        {
            foreach (var link in root.Descendants<Hyperlink>())
            {
                var a = link.Anchor?.Value;
                if (!string.IsNullOrEmpty(a))
                    set.Add(a!);
            }
            var instructions = new Stack<System.Text.StringBuilder?>();
            foreach (var element in root.Descendants())
            {
                if (element is SimpleField simple &&
                    (DxpFieldInstructionClassifier.TryGetHyperlinkedReferenceName(simple.Instruction?.Value,
                        out var simpleBookmark) ||
                     DxpFieldInstructionClassifier.TryGetDynamicPageRefName(simple.Instruction?.Value,
                        out simpleBookmark)))
                    set.Add(simpleBookmark);
                if (element is FieldChar marker)
                {
                    if (marker.FieldCharType?.Value == FieldCharValues.Begin)
                    {
                        if (instructions.Count > 0)
                            instructions.Peek()?.Append('{');
                        instructions.Push(new System.Text.StringBuilder());
                    }
                    else if (marker.FieldCharType?.Value == FieldCharValues.Separate && instructions.Count > 0)
                    {
                        var instruction = instructions.Pop();
                        if (DxpFieldInstructionClassifier.TryGetHyperlinkedReferenceName(instruction?.ToString(),
                                out var bookmark) ||
                            DxpFieldInstructionClassifier.TryGetDynamicPageRefName(instruction?.ToString(),
                                out bookmark))
                            set.Add(bookmark);
                        instructions.Push(null);
                    }
                    else if (marker.FieldCharType?.Value == FieldCharValues.End && instructions.Count > 0)
                    {
                        instructions.Pop();
                        if (instructions.Count > 0)
                            instructions.Peek()?.Append('}');
                    }
                }
                else if (element is FieldCode code && instructions.Count > 0)
                    instructions.Peek()?.Append(code.Text);
            }
        }

        return set;
    }

    public IDisposable PushCurrentPart(OpenXmlPart? part)
    {
        var previous = CurrentPart;
        if (part != null)
            CurrentPart = part;
        return DxpDisposable.Create(() => CurrentPart = previous);
    }

    IDisposable IDxpMutableDocumentContext.PushCurrentPart(OpenXmlPart? part) => PushCurrentPart(part);

    public IDisposable PushChangeScope(bool keepAccept, bool keepReject, DxpChangeInfo changeInfo)
    {
        _editStateStack.Push(new DxpEditState(keepAccept, keepReject, changeInfo));
        return DxpDisposable.Create(() => _editStateStack.Pop());
    }
}

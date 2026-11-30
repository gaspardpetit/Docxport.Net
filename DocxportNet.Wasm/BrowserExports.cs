using System.Runtime.InteropServices.JavaScript;
using System.Runtime.Versioning;
using System.Text.Json;
using System.Text.Json.Serialization;
using DocxportNet.Doc;
using DocxportNet.API;
using DocxportNet.Fields;
using DocxportNet.Omml;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Markdown;
using DocxportNet.Visitors.PlainText;
using DocxportNet.Visitors.Pdf;

namespace DocxportNet.Wasm;

public static partial class BrowserExports
{
    private static readonly BrowserPdfFonts PdfFonts = new();
    private static bool _pdfFontsConfigured;

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static void RegisterPdfFont(string family, byte[] fontBytes) =>
        PdfFonts.Register(family, fontBytes);

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static void RegisterPdfFontFace(string family, bool bold, bool italic, byte[] fontBytes) =>
        PdfFonts.Register(family, bold, italic, fontBytes);

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static string InspectPdfFontFamilies(byte[] documentBytes)
    {
        ValidateBytes(documentBytes);
        return JsonSerializer.Serialize(BrowserPdfFontPreflight.Families(documentBytes),
            BrowserJsonContext.Default.StringArray);
    }

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static byte[] ExportPdf(byte[] docxBytes, string requestJson,
        [JSMarshalAs<JSType.Function<JSType.String>>] Action<string>? onProgress)
    {
        var request = DeserializeExportRequest(requestJson);
        if (request.Format != BrowserExportFormat.Pdf)
            throw new ArgumentException("PDF export requires format 'pdf'.", nameof(requestJson));
        ValidateBytes(docxBytes);
        if (PdfFonts.Families.Count == 0)
            throw new InvalidOperationException("Register a PDF font before exporting PDF in the browser.");
        if (!_pdfFontsConfigured)
        {
            DxpPdfFonts.Configure(PdfFonts);
            _pdfFontsConfigured = true;
        }

        var options = CreateExportOptionsOrDefault(request.Fields);
        if (onProgress != null)
            options.Progress = new BrowserProgress(onProgress);
        string family = request.PdfFontFamily ?? PdfFonts.Families.First();
        if (!PdfFonts.IsAvailable(family, false, false))
            throw new ArgumentException($"PDF font family '{family}' is not registered.", nameof(requestJson));
        var visitor = new DxpFlowPdfVisitor(fontFamily: family,
            availableFontFamilies: PdfFonts.Families, fontProvider: PdfFonts);
        if (request.Fields?.Variables != null)
            foreach (var item in request.Fields.Variables)
                visitor.FieldEval.Context.SetDocVariable(item.Key, item.Value);
        return DxpExport.ExportToBytes(docxBytes, visitor, options);
    }

    private sealed class BrowserProgress(Action<string> callback) : IProgress<DxpExportProgress>
    {
        public void Report(DxpExportProgress value) => callback(
            JsonSerializer.Serialize(new BrowserExportProgress {
                Phase = value.Phase.ToString().ToLowerInvariant(),
                CompletedUnits = value.CompletedUnits,
                TotalUnits = value.TotalUnits,
                Percentage = value.Percentage
            }, BrowserJsonContext.Default.BrowserExportProgress));
    }

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static string ConvertOmml(string omml, string format) => format.ToLowerInvariant() switch
    {
        "mathml" or "html" => DxpOmmlConverter.ToMathMl(omml),
        "latex" => DxpOmmlConverter.ToLatex(omml),
        "unicodemath" => DxpOmmlConverter.ToUnicodeMath(omml),
        "text" => DxpOmmlConverter.ToText(omml),
        _ => throw new ArgumentException("OMML format must be mathml, html, latex, unicodemath, or text.", nameof(format))
    };

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static string Export(
        byte[] docxBytes,
        string requestJson,
        [JSMarshalAs<JSType.Function<JSType.String>>] Action<string>? onProgress)
        => ExportCore(docxBytes, DeserializeExportRequest(requestJson), onProgress);

    private static string ExportCore(
        byte[] docxBytes,
        BrowserExportRequest request,
        Action<string>? onProgress = null)
    {
        ValidateBytes(docxBytes);
        var eval = CreateFieldEval(request.Fields);
        var exportOptions = CreateExportOptionsOrDefault(request.Fields);
        if (onProgress != null)
            exportOptions.Progress = new BrowserProgress(onProgress);

        return request.Format switch
        {
            BrowserExportFormat.Html => DxpExport.ExportToString(docxBytes,
                new DxpHtmlVisitor(CreateHtmlConfig(request), fieldEval: eval), exportOptions),
            BrowserExportFormat.Markdown => DxpExport.ExportToString(docxBytes,
                new DxpMarkdownVisitor(CreateMarkdownConfig(request), fieldEval: eval), exportOptions),
            BrowserExportFormat.Text => DxpExport.ExportToString(docxBytes,
                new DxpPlainTextVisitor(CreateTextConfig(request), fieldEval: eval), exportOptions),
            _ => throw new ArgumentOutOfRangeException(nameof(request.Format))
        };
    }

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static byte[] ProjectDocx(byte[] docBytes)
        => ProjectDocxCore(docBytes);

    private static byte[] ProjectDocxCore(byte[] docBytes)
    {
        ValidateBytes(docBytes);
        return DxpDocToDocx.Project(docBytes).DocxBytes;
    }

    public static byte[] ProjectDocxForTests(byte[] docBytes) => ProjectDocxCore(docBytes);

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static byte[] ExportDoc(byte[] inputBytes, string requestJson)
        => ExportDocCore(inputBytes, DeserializeResolveRequest(requestJson));

    private static byte[] ExportDocCore(byte[] inputBytes, BrowserResolveRequest request)
    {
        ValidateBytes(inputBytes);
        var fields = request.Fields ?? new BrowserFieldOptions();
        return DxpDocExport.Export(inputBytes,
            CreateExportOptions(fields, BrowserFieldMode.Evaluate),
            fieldEval: CreateFieldEval(fields));
    }

    public static byte[] ExportDocForTests(byte[] inputBytes, BrowserResolveRequest request)
        => ExportDocCore(inputBytes, request);

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static byte[] EditDocEnvelope(byte[] docBytes, string editsJson)
    {
        if (string.IsNullOrWhiteSpace(editsJson))
            throw new ArgumentException("An envelope edit request is required.", nameof(editsJson));
        var edits = JsonSerializer.Deserialize(editsJson, BrowserJsonContext.Default.BrowserDocEnvelopeEditArray)
            ?? throw new ArgumentException("The envelope edit request is empty.", nameof(editsJson));
        return EditDocEnvelopeCore(docBytes, edits);
    }

    public static byte[] EditDocEnvelopeForTests(byte[] docBytes, BrowserDocEnvelopeEdit[] edits)
        => EditDocEnvelopeCore(docBytes, edits);

    private static byte[] EditDocEnvelopeCore(byte[] docBytes, BrowserDocEnvelopeEdit[] edits)
    {
        ValidateBytes(docBytes);
        if (edits == null || edits.Length == 0)
            throw new ArgumentException("At least one envelope edit is required.", nameof(edits));
        using var editor = DocEditor.Open(docBytes);
        foreach (var edit in edits)
        {
            if (edit == null) throw new ArgumentException("An envelope edit is null.", nameof(edits));
            switch (edit.Operation?.ToLowerInvariant())
            {
                case "set":
                    editor.SetEmailEnvelope((edit.Envelope ??
                        throw new ArgumentException("A set edit requires an envelope.", nameof(edits))).ToModel());
                    break;
                case "visibility":
                    editor.SetEmailEnvelopeVisibility(edit.Visible ??
                        throw new ArgumentException("A visibility edit requires visible.", nameof(edits)));
                    break;
                case "remove":
                    editor.RemoveEmailEnvelope();
                    break;
                default:
                    throw new ArgumentException("Envelope edit operation must be set, visibility, or remove.", nameof(edits));
            }
        }
        return editor.Save();
    }

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static byte[] ResolveDocx(byte[] docxBytes, string requestJson)
        => ResolveDocxCore(docxBytes, DeserializeResolveRequest(requestJson));

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static string SimplifyDocx(byte[] docxBytes, string optionsJson)
        => SimplifyDocxCore(docxBytes, optionsJson);

    public static string SimplifyDocxForTests(byte[] docxBytes, string optionsJson)
        => SimplifyDocxCore(docxBytes, optionsJson);

    private static string SimplifyDocxCore(byte[] docxBytes, string optionsJson)
    {
        ValidateBytes(docxBytes);
        var options = JsonSerializer.Deserialize(optionsJson, BrowserJsonContext.Default.DxpDocxSimplificationOptions)
            ?? throw new ArgumentException("Simplification options must be a JSON object.", nameof(optionsJson));
        return JsonSerializer.Serialize(DxpDocxSimplifier.Simplify(docxBytes, options),
            BrowserJsonContext.Default.DxpDocxSimplificationResult);
    }

    [JSExport]
    [SupportedOSPlatform("browser")]
    public static string Inspect(byte[] docxBytes)
        => JsonSerializer.Serialize(InspectCore(docxBytes), BrowserJsonContext.Default.BrowserDocumentInfo);

    public static BrowserDocumentInfo InspectForTests(byte[] docxBytes) => InspectCore(docxBytes);

    private static BrowserDocumentInfo InspectCore(byte[] inputBytes)
    {
        ValidateBytes(inputBytes);
        var metadata = DxpMetadata.Inspect(inputBytes);
        return new BrowserDocumentInfo
        {
            CoreProperties = metadata.CoreProperties,
            ExtendedProperties = metadata.ExtendedProperties,
            Language = metadata.Language,
            HasTrackedChanges = metadata.HasTrackedChanges,
            HasComments = metadata.HasComments
        };
    }

    private static byte[] ResolveDocxCore(byte[] docxBytes, BrowserResolveRequest request)
    {
        ValidateBytes(docxBytes);
        var fields = request.Fields ?? new BrowserFieldOptions();
        var options = CreateExportOptions(fields, BrowserFieldMode.Evaluate);
        options.DocxSimplification = request.Simplification;
        return DxpDocxExport.Export(docxBytes, options,
            fieldEval: CreateFieldEval(fields));
    }

    public static string ExportForTests(byte[] docxBytes, BrowserExportRequest request) =>
        ExportCore(docxBytes, request);

    public static string ExportForTests(
        byte[] docxBytes,
        BrowserExportRequest request,
        Action<string> onProgress) => ExportCore(docxBytes, request, onProgress);

    public static byte[] ResolveDocxForTests(byte[] docxBytes, BrowserResolveRequest request) =>
        ResolveDocxCore(docxBytes, request);

    private static BrowserExportRequest DeserializeExportRequest(string json)
    {
        if (string.IsNullOrWhiteSpace(json))
            throw new ArgumentException("A JSON request is required.", nameof(json));
        return JsonSerializer.Deserialize(json, BrowserJsonContext.Default.BrowserExportRequest)
            ?? throw new ArgumentException("The JSON request was empty.", nameof(json));
    }

    private static BrowserResolveRequest DeserializeResolveRequest(string json)
    {
        if (string.IsNullOrWhiteSpace(json))
            throw new ArgumentException("A JSON request is required.", nameof(json));
        return JsonSerializer.Deserialize(json, BrowserJsonContext.Default.BrowserResolveRequest)
            ?? throw new ArgumentException("The JSON request was empty.", nameof(json));
    }

    private static void ValidateBytes(byte[] bytes)
    {
        if (bytes == null || bytes.Length == 0)
            throw new ArgumentException("A non-empty DOC or DOCX byte array is required.", nameof(bytes));
    }

    private static DxpFieldEval CreateFieldEval(BrowserFieldOptions? fields)
    {
        var eval = new DxpFieldEval();
        if (fields?.Variables != null)
            foreach (var item in fields.Variables)
                eval.Context.SetDocVariable(item.Key, item.Value);
        return eval;
    }

    private static DxpExportOptions CreateExportOptionsOrDefault(BrowserFieldOptions? fields) =>
        CreateExportOptions(fields ?? new BrowserFieldOptions(), BrowserFieldMode.Cache);

    private static DxpExportOptions CreateExportOptions(
        BrowserFieldOptions fields,
        BrowserFieldMode defaultMode = BrowserFieldMode.Cache) => new()
    {
        FieldEvalMode = (fields.Mode ?? defaultMode) switch
        {
            BrowserFieldMode.None => DxpFieldEvalExportMode.None,
            BrowserFieldMode.Evaluate => DxpFieldEvalExportMode.Evaluate,
            _ => DxpFieldEvalExportMode.Cache
        }
    };

    private static DxpHtmlVisitorConfig CreateHtmlConfig(BrowserExportRequest request)
    {
        var config = request.Preset == BrowserPreset.Plain
            ? DxpHtmlVisitorConfig.CreatePlainConfig()
            : DxpHtmlVisitorConfig.CreateRichConfig();
        config.TrackedChangeMode = DxpTrackedChangeMode.AcceptChanges;
        var o = request.Html;
        if (o == null) return config;
        if (o.MathOutputFormat.HasValue) config.MathOutputFormat = ToMathOutputFormat(o.MathOutputFormat.Value);
        if (o.EmitImages.HasValue) config.EmitImages = o.EmitImages.Value;
        if (o.EmitParagraphMetadata.HasValue) config.EmitParagraphMetadata = o.EmitParagraphMetadata.Value;
        if (o.EmitStyleFont.HasValue) config.EmitStyleFont = o.EmitStyleFont.Value;
        if (o.EmitRunColor.HasValue) config.EmitRunColor = o.EmitRunColor.Value;
        if (o.EmitRunBackground.HasValue) config.EmitRunBackground = o.EmitRunBackground.Value;
        if (o.EmitTableBorders.HasValue) config.EmitTableBorders = o.EmitTableBorders.Value;
        if (o.EmitDocumentColors.HasValue) config.EmitDocumentColors = o.EmitDocumentColors.Value;
        if (o.EmitParagraphAlignment.HasValue) config.EmitParagraphAlignment = o.EmitParagraphAlignment.Value;
        if (o.PreserveListSymbols.HasValue) config.PreserveListSymbols = o.PreserveListSymbols.Value;
        if (o.RichTables.HasValue) config.RichTables = o.RichTables.Value;
        if (o.EmitSectionHeadersFooters.HasValue) config.EmitSectionHeadersFooters = o.EmitSectionHeadersFooters.Value;
        if (o.EmitUnreferencedBookmarks.HasValue) config.EmitUnreferencedBookmarks = o.EmitUnreferencedBookmarks.Value;
        if (o.EmitPageNumbers.HasValue) config.EmitPageNumbers = o.EmitPageNumbers.Value;
        if (o.EmitCachedPageBreakAnnotations.HasValue) config.EmitCachedPageBreakAnnotations = o.EmitCachedPageBreakAnnotations.Value;
        if (o.EmitFieldInstructions.HasValue) config.EmitFieldInstructions = o.EmitFieldInstructions.Value;
        if (o.UsePlainComments.HasValue) config.UsePlainComments = o.UsePlainComments.Value;
        if (o.EmitCustomProperties.HasValue) config.EmitCustomProperties = o.EmitCustomProperties.Value;
        if (o.EmitTimeline.HasValue) config.EmitTimeline = o.EmitTimeline.Value;
        if (o.StylesheetHref != null) config.StylesheetHref = o.StylesheetHref;
        if (o.EmbedDefaultStylesheet.HasValue) config.EmbedDefaultStylesheet = o.EmbedDefaultStylesheet.Value;
        if (o.RootCssClass != null) config.RootCssClass = o.RootCssClass;
        if (o.TrackedChangeMode.HasValue) config.TrackedChangeMode = ToTrackedMode(o.TrackedChangeMode.Value);
        if (o.HeaderSelection.HasValue) config.HeaderSelection = ToHeaderFooter(o.HeaderSelection.Value);
        if (o.FooterSelection.HasValue) config.FooterSelection = ToHeaderFooter(o.FooterSelection.Value);
        return config;
    }

    private static DxpMarkdownVisitorConfig CreateMarkdownConfig(BrowserExportRequest request)
    {
        var config = request.Preset == BrowserPreset.Plain
            ? DxpMarkdownVisitorConfig.CreatePlainConfig()
            : DxpMarkdownVisitorConfig.CreateRichConfig();
        config.TrackedChangeMode = DxpTrackedChangeMode.AcceptChanges;
        var o = request.Markdown;
        if (o == null) return config;
        if (o.MathOutputFormat.HasValue) config.MathOutputFormat = ToMathOutputFormat(o.MathOutputFormat.Value);
        if (o.EmitMathDelimiters.HasValue) config.EmitMathDelimiters = o.EmitMathDelimiters.Value;
        if (o.MathDelimiterStyle.HasValue) config.MathDelimiterStyle = ToMathDelimiterStyle(o.MathDelimiterStyle.Value);
        if (o.EmitImages.HasValue) config.EmitImages = o.EmitImages.Value;
        if (o.EmitStyleFont.HasValue) config.EmitStyleFont = o.EmitStyleFont.Value;
        if (o.EmitRunColor.HasValue) config.EmitRunColor = o.EmitRunColor.Value;
        if (o.EmitRunBackground.HasValue) config.EmitRunBackground = o.EmitRunBackground.Value;
        if (o.EmitTableBorders.HasValue) config.EmitTableBorders = o.EmitTableBorders.Value;
        if (o.EmitDocumentColors.HasValue) config.EmitDocumentColors = o.EmitDocumentColors.Value;
        if (o.EmitParagraphAlignment.HasValue) config.EmitParagraphAlignment = o.EmitParagraphAlignment.Value;
        if (o.EmitRichLayoutHtml.HasValue) config.EmitRichLayoutHtml = o.EmitRichLayoutHtml.Value;
        if (o.PreserveListSymbols.HasValue) config.PreserveListSymbols = o.PreserveListSymbols.Value;
        if (o.RichTables.HasValue) config.RichTables = o.RichTables.Value;
        if (o.UsePlainCodeBlocks.HasValue) config.UsePlainCodeBlocks = o.UsePlainCodeBlocks.Value;
        if (o.UseMarkdownInlineStyles.HasValue) config.UseMarkdownInlineStyles = o.UseMarkdownInlineStyles.Value;
        if (o.EmitSectionHeadersFooters.HasValue) config.EmitSectionHeadersFooters = o.EmitSectionHeadersFooters.Value;
        if (o.EmitUnreferencedBookmarks.HasValue) config.EmitUnreferencedBookmarks = o.EmitUnreferencedBookmarks.Value;
        if (o.EmitPageNumbers.HasValue) config.EmitPageNumbers = o.EmitPageNumbers.Value;
        if (o.EmitCachedPageBreakAnnotations.HasValue) config.EmitCachedPageBreakAnnotations = o.EmitCachedPageBreakAnnotations.Value;
        if (o.EmitFieldInstructions.HasValue) config.EmitFieldInstructions = o.EmitFieldInstructions.Value;
        if (o.UsePlainComments.HasValue) config.UsePlainComments = o.UsePlainComments.Value;
        if (o.EmitCustomProperties.HasValue) config.EmitCustomProperties = o.EmitCustomProperties.Value;
        if (o.EmitTimeline.HasValue) config.EmitTimeline = o.EmitTimeline.Value;
        if (o.TrackedChangeMode.HasValue) config.TrackedChangeMode = ToTrackedMode(o.TrackedChangeMode.Value);
        return config;
    }

    private static DxpPlainTextVisitorConfig CreateTextConfig(BrowserExportRequest request)
    {
        var config = DxpPlainTextVisitorConfig.CreateAcceptConfig();
        var o = request.Text;
        if (o == null) return config;
        if (o.MathOutputFormat.HasValue) config.MathOutputFormat = ToMathOutputFormat(o.MathOutputFormat.Value);
        if (o.TrackedChangeMode.HasValue)
            config.TrackedChangeMode = o.TrackedChangeMode == BrowserTrackedChangeMode.Reject
                ? DxpPlainTextTrackedChangeMode.RejectChanges
                : DxpPlainTextTrackedChangeMode.AcceptChanges;
        if (o.ImagePlaceholder != null) config.ImagePlaceholder = o.ImagePlaceholder;
        if (o.EmitDocumentProperties.HasValue) config.EmitDocumentProperties = o.EmitDocumentProperties.Value;
        if (o.EmitCustomProperties.HasValue) config.EmitCustomProperties = o.EmitCustomProperties.Value;
        return config;
    }

    private static DxpTrackedChangeMode ToTrackedMode(BrowserTrackedChangeMode mode) => mode switch
    {
        BrowserTrackedChangeMode.Accept => DxpTrackedChangeMode.AcceptChanges,
        BrowserTrackedChangeMode.Reject => DxpTrackedChangeMode.RejectChanges,
        BrowserTrackedChangeMode.Split => DxpTrackedChangeMode.SplitChanges,
        _ => DxpTrackedChangeMode.InlineChanges
    };

    private static DxpHeaderFooterSelection ToHeaderFooter(BrowserHeaderFooterSelection value) => value switch
    {
        BrowserHeaderFooterSelection.None => DxpHeaderFooterSelection.None,
        BrowserHeaderFooterSelection.Last => DxpHeaderFooterSelection.Last,
        _ => DxpHeaderFooterSelection.First
    };

    private static DxpOmmlOutputFormat? ToMathOutputFormat(BrowserMathOutputFormat value) => value switch
    {
        BrowserMathOutputFormat.None => null,
        BrowserMathOutputFormat.MathMl => DxpOmmlOutputFormat.MathMl,
        BrowserMathOutputFormat.Latex => DxpOmmlOutputFormat.Latex,
        BrowserMathOutputFormat.UnicodeMath => DxpOmmlOutputFormat.UnicodeMath,
        _ => DxpOmmlOutputFormat.Text,
    };

    private static DxpMarkdownMathDelimiterStyle ToMathDelimiterStyle(BrowserMathDelimiterStyle value) => value switch
    {
        BrowserMathDelimiterStyle.Backslash => DxpMarkdownMathDelimiterStyle.Backslash,
        BrowserMathDelimiterStyle.Auto => DxpMarkdownMathDelimiterStyle.Auto,
        _ => DxpMarkdownMathDelimiterStyle.Dollar,
    };

}

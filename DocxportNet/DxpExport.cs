using DocumentFormat.OpenXml.Packaging;
using DocxportNet.Doc;
using DocxportNet.API;
using DocxportNet.Fields;
using DocxportNet.Fields.Eval;
using DocxportNet.Fields.Resolution;
using DocxportNet.Middleware;
using DocxportNet.Walker;
using Microsoft.Extensions.Logging;
using System.Diagnostics;

namespace DocxportNet;

/// <summary>
/// High-level helpers for running a <see cref="DxpIVisitor"/> against a DOCX or binary DOC source and collecting the result.
/// These overloads cover common entry points (file path, in-memory bytes, already-open <see cref="WordprocessingDocument"/>)
/// and common sinks (existing <see cref="TextWriter"/>, returning a <see cref="string"/>, or writing to a file).
/// Binary DOC sources are projected to a basic DOCX before walking; only main-document text is currently projected.
/// </summary>
public static class DxpExport
{
    /// <summary>
    /// Export to a text string using a <see cref="DxpITextVisitor"/> and a DOC or DOCX file path.
    /// </summary>
    public static string ExportToString(string docxPath, DxpITextVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        using var writer = new StringWriter();
        visitor.SetOutput(writer);
        try
        {
            var walker = RunWalker(docxPath, visitor, options, logger);
            walker.ReportCompleted();
            return writer.ToString();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a text string using a <see cref="DxpITextVisitor"/> and a DOC or DOCX file path.
    /// </summary>
    public static string ExportToString(string docxPath, DxpITextVisitor visitor, ILogger? logger = null)
    {
        return ExportToString(docxPath, visitor, options: null, logger);
    }

    /// <summary>
    /// Drive a visitor without caring about output (e.g., collectors). A null sink is assigned.
    /// </summary>
    public static void Export(string docxPath, DxpIVisitor visitor, ILogger? logger = null)
    {
        visitor.SetOutput(Stream.Null);
        try
        {
            RunWalker(docxPath, visitor, options: null, logger).ReportCompleted();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Drive a visitor without caring about output (e.g., collectors). A null sink is assigned.
    /// </summary>
    public static void Export(string docxPath, DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        visitor.SetOutput(Stream.Null);
        try
        {
            RunWalker(docxPath, visitor, options, logger).ReportCompleted();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a text string using a <see cref="DxpITextVisitor"/> and an already-open <see cref="WordprocessingDocument"/>.
    /// The document remains open; disposal is left to the caller.
    /// </summary>
    public static string ExportToString(WordprocessingDocument document, DxpITextVisitor visitor, ILogger? logger = null)
    {
        return ExportToString(document, visitor, options: null, logger);
    }

    /// <summary>
    /// Export to a text string using a <see cref="DxpITextVisitor"/> and an already-open <see cref="WordprocessingDocument"/>.
    /// The document remains open; disposal is left to the caller.
    /// </summary>
    public static string ExportToString(WordprocessingDocument document, DxpITextVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        using var writer = new StringWriter();
        visitor.SetOutput(writer);
        try
        {
            RunWalker(document, visitor, options, logger).ReportCompleted();
            return writer.ToString();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a text string using a <see cref="DxpITextVisitor"/> and in-memory DOC or DOCX bytes.
    /// </summary>
    public static string ExportToString(byte[] docxBytes, DxpITextVisitor visitor, ILogger? logger = null)
    {
        return ExportToString(docxBytes, visitor, options: null, logger);
    }

    /// <summary>
    /// Export to a text string using a <see cref="DxpITextVisitor"/> and in-memory DOC or DOCX bytes.
    /// </summary>
    public static string ExportToString(byte[] docxBytes, DxpITextVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        using var stream = new MemoryStream(DocInputProjection.ProjectIfDoc(docxBytes), writable: false);
        using var document = WordprocessingDocument.Open(stream, false);
        return ExportToString(document, visitor, options, logger);
    }

    /// <summary>
    /// Export to a byte array using a <see cref="DxpIVisitor"/> and a DOC or DOCX file path.
    /// </summary>
    public static byte[] ExportToBytes(string docxPath, DxpIVisitor visitor, ILogger? logger = null)
    {
        using var ms = new MemoryStream();
        visitor.SetOutput(ms);
        try
        {
            RunWalker(docxPath, visitor, options: null, logger).ReportCompleted();
            return ms.ToArray();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a byte array using a <see cref="DxpIVisitor"/> and a DOC or DOCX file path.
    /// </summary>
    public static byte[] ExportToBytes(string docxPath, DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        using var ms = new MemoryStream();
        visitor.SetOutput(ms);
        try
        {
            RunWalker(docxPath, visitor, options, logger).ReportCompleted();
            return ms.ToArray();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a byte array using a <see cref="DxpIVisitor"/> and an already-open <see cref="WordprocessingDocument"/>.
    /// </summary>
    public static byte[] ExportToBytes(WordprocessingDocument document, DxpIVisitor visitor, ILogger? logger = null)
    {
        using var ms = new MemoryStream();
        visitor.SetOutput(ms);
        try
        {
            RunWalker(document, visitor, options: null, logger).ReportCompleted();
            return ms.ToArray();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a byte array using a <see cref="DxpIVisitor"/> and an already-open <see cref="WordprocessingDocument"/>.
    /// </summary>
    public static byte[] ExportToBytes(WordprocessingDocument document, DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        using var ms = new MemoryStream();
        visitor.SetOutput(ms);
        try
        {
            RunWalker(document, visitor, options, logger).ReportCompleted();
            return ms.ToArray();
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Export to a byte array using a <see cref="DxpIVisitor"/> and in-memory DOC or DOCX bytes.
    /// </summary>
    public static byte[] ExportToBytes(byte[] docxBytes, DxpIVisitor visitor, ILogger? logger = null)
    {
        return ExportToBytes(docxBytes, visitor, options: null, logger);
    }

    public static IReadOnlyList<string> ExportToStrings(
        string docxPath,
        IDxpMergeRecordCursor cursor,
        Func<DxpFieldEval, DxpITextVisitor> visitorFactory,
        DxpFieldEval? fieldEval = null,
        DxpExportOptions? options = null,
        ILogger? logger = null)
    {
        var projected = DocInputProjection.ProjectIfDoc(docxPath);
        if (projected == null)
        {
            using var document = WordprocessingDocument.Open(docxPath, false);
            return ExportToStrings(document, cursor, visitorFactory, fieldEval, options, logger);
        }
        using var stream = new MemoryStream(projected, writable: false);
        using var binaryDocument = WordprocessingDocument.Open(stream, false);
        return ExportToStrings(binaryDocument, cursor, visitorFactory, fieldEval, options, logger);
    }

    public static IReadOnlyList<string> ExportToStrings(
        WordprocessingDocument document,
        IDxpMergeRecordCursor cursor,
        Func<DxpFieldEval, DxpITextVisitor> visitorFactory,
        DxpFieldEval? fieldEval = null,
        DxpExportOptions? options = null,
        ILogger? logger = null)
    {
        if (document == null)
            throw new ArgumentNullException(nameof(document));
        if (cursor == null)
            throw new ArgumentNullException(nameof(cursor));
        if (visitorFactory == null)
            throw new ArgumentNullException(nameof(visitorFactory));

        var eval = fieldEval ?? new DxpFieldEval(logger: logger);
        eval.Context.MergeCursor = cursor;

        var exportOptions = options ?? new DxpExportOptions { FieldEvalMode = DxpFieldEvalExportMode.Evaluate };
        return RunMergeLoop(cursor, eval, () => {
            var visitor = visitorFactory(eval);
            return ExportToString(document, visitor, exportOptions, logger);
        });
    }

    public static IReadOnlyList<string> ExportToStrings(
        IDxpMergeRecordCursor cursor,
        Func<DxpFieldEval, string> outputFactory,
        DxpFieldEval? fieldEval = null,
        ILogger? logger = null)
    {
        if (cursor == null)
            throw new ArgumentNullException(nameof(cursor));
        if (outputFactory == null)
            throw new ArgumentNullException(nameof(outputFactory));

        var eval = fieldEval ?? new DxpFieldEval(logger: logger);
        eval.Context.MergeCursor = cursor;

        return RunMergeLoop(cursor, eval, () => outputFactory(eval));
    }

    public static IReadOnlyList<string> ExportToFiles(
        string docxPath,
        IDxpMergeRecordCursor cursor,
        Func<DxpFieldEval, DxpITextVisitor> visitorFactory,
        Func<int, string> outputPathFactory,
        DxpFieldEval? fieldEval = null,
        DxpExportOptions? options = null,
        ILogger? logger = null)
    {
        var projected = DocInputProjection.ProjectIfDoc(docxPath);
        if (projected == null)
        {
            using var document = WordprocessingDocument.Open(docxPath, false);
            return ExportToFiles(document, cursor, visitorFactory, outputPathFactory, fieldEval, options, logger);
        }
        using var stream = new MemoryStream(projected, writable: false);
        using var binaryDocument = WordprocessingDocument.Open(stream, false);
        return ExportToFiles(binaryDocument, cursor, visitorFactory, outputPathFactory, fieldEval, options, logger);
    }

    public static IReadOnlyList<string> ExportToFiles(
        WordprocessingDocument document,
        IDxpMergeRecordCursor cursor,
        Func<DxpFieldEval, DxpITextVisitor> visitorFactory,
        Func<int, string> outputPathFactory,
        DxpFieldEval? fieldEval = null,
        DxpExportOptions? options = null,
        ILogger? logger = null)
    {
        if (outputPathFactory == null)
            throw new ArgumentNullException(nameof(outputPathFactory));

        var outputs = ExportToStrings(document, cursor, visitorFactory, fieldEval, options, logger);
        for (int i = 0; i < outputs.Count; i++)
        {
            var path = outputPathFactory(i);
            if (string.IsNullOrWhiteSpace(path))
                continue;
            File.WriteAllText(path, outputs[i]);
        }
        return outputs;
    }

    /// <summary>
    /// Export to a byte array using a <see cref="DxpIVisitor"/> and in-memory DOC or DOCX bytes.
    /// </summary>
    public static byte[] ExportToBytes(byte[] docxBytes, DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger = null)
    {
        using var stream = new MemoryStream(DocInputProjection.ProjectIfDoc(docxBytes), writable: false);
        using var document = WordprocessingDocument.Open(stream, false);
        return ExportToBytes(document, visitor, options, logger);
    }

    /// <summary>
    /// Walks the DOC or DOCX at <paramref name="docxPath"/> with <paramref name="visitor"/> and returns the collected text.
    /// </summary>
    public static string ExportToFile(string docxPath, DxpIVisitor visitor, string outputPath, ILogger? logger = null)
    {
        return ExportToFile(docxPath, visitor, outputPath, options: null, logger);
    }

    /// <summary>
    /// Walks the DOC or DOCX at <paramref name="docxPath"/> with <paramref name="visitor"/> and writes the output to <paramref name="outputPath"/>.
    /// </summary>
    public static string ExportToFile(string docxPath, DxpIVisitor visitor, string outputPath, DxpExportOptions? options, ILogger? logger = null)
    {
        CreateParentDirectory(outputPath);

        using var fileStream = File.Create(outputPath);
        visitor.SetOutput(fileStream);
        try
        {
            var walker = RunWalker(docxPath, visitor, options, logger);
            fileStream.Flush();
            walker.ReportCompleted();
            return outputPath;
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    /// <summary>
    /// Walks in-memory DOC or DOCX bytes with <paramref name="visitor"/> and writes the output to <paramref name="outputPath"/>.
    /// </summary>
    public static string ExportToFile(byte[] docxBytes, DxpIVisitor visitor, string outputPath, ILogger? logger = null)
    {
        return ExportToFile(docxBytes, visitor, outputPath, options: null, logger);
    }

    /// <summary>
    /// Walks in-memory DOC or DOCX bytes with <paramref name="visitor"/> and writes the output to <paramref name="outputPath"/>.
    /// </summary>
    public static string ExportToFile(byte[] docxBytes, DxpIVisitor visitor, string outputPath, DxpExportOptions? options, ILogger? logger = null)
    {
        using var stream = new MemoryStream(DocInputProjection.ProjectIfDoc(docxBytes), writable: false);
        using var document = WordprocessingDocument.Open(stream, false);
        return ExportToFile(document, visitor, outputPath, options, logger);
    }

    /// <summary>
    /// Walks an already-open <see cref="WordprocessingDocument"/> with <paramref name="visitor"/> and writes the output to <paramref name="outputPath"/>.
    /// The document remains open; disposal is left to the caller.
    /// </summary>
    public static string ExportToFile(WordprocessingDocument document, DxpIVisitor visitor, string outputPath, ILogger? logger = null)
    {
        return ExportToFile(document, visitor, outputPath, options: null, logger);
    }

    /// <summary>
    /// Walks an already-open <see cref="WordprocessingDocument"/> with <paramref name="visitor"/> and writes the output to <paramref name="outputPath"/>.
    /// The document remains open; disposal is left to the caller.
    /// </summary>
    public static string ExportToFile(WordprocessingDocument document, DxpIVisitor visitor, string outputPath, DxpExportOptions? options, ILogger? logger = null)
    {
        CreateParentDirectory(outputPath);

        using var fileStream = File.Create(outputPath);
        visitor.SetOutput(fileStream);
        try
        {
            var walker = RunWalker(document, visitor, options, logger);
            fileStream.Flush();
            walker.ReportCompleted();
            return outputPath;
        }
        finally
        {
            DisposeVisitor(visitor);
        }
    }

    private static void CreateParentDirectory(string path)
    {
        string? directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);
    }

    private static DxpWalker RunWalker(string docxPath, DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger)
    {
        logger?.LogDebug("Export step start: {Step}. Input: {InputPath}", "Run walker (path)", docxPath);
        var runTimer = Stopwatch.StartNew();
        try
        {
            logger?.LogDebug("Export step start: {Step}", "Build middleware pipeline");
            var middlewareTimer = Stopwatch.StartNew();
            var wrapped = WrapWithFieldEvalMiddleware(visitor, options, logger);
            logger?.LogDebug("Export step finish: {Step} ({ElapsedMs} ms)", "Build middleware pipeline", middlewareTimer.ElapsedMilliseconds);

            var walker = new DxpWalker(logger, options?.Progress);
            var projected = DocInputProjection.ProjectIfDoc(docxPath);
            if (projected == null)
                walker.Accept(docxPath, wrapped);
            else
            {
                using var stream = new MemoryStream(projected, writable: false);
                using var document = WordprocessingDocument.Open(stream, false);
                walker.Accept(document, wrapped);
            }
            logger?.LogDebug("Export step finish: {Step} ({ElapsedMs} ms)", "Run walker (path)", runTimer.ElapsedMilliseconds);
            return walker;
        }
        catch (Exception ex)
        {
            logger?.LogDebug(ex, "Export step failed: {Step} ({ElapsedMs} ms). Input: {InputPath}", "Run walker (path)", runTimer.ElapsedMilliseconds, docxPath);
            throw;
        }
    }

    private static DxpWalker RunWalker(WordprocessingDocument document, DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger)
    {
        logger?.LogDebug("Export step start: {Step}", "Run walker (document)");
        var runTimer = Stopwatch.StartNew();
        try
        {
            logger?.LogDebug("Export step start: {Step}", "Build middleware pipeline");
            var middlewareTimer = Stopwatch.StartNew();
            var wrapped = WrapWithFieldEvalMiddleware(visitor, options, logger);
            logger?.LogDebug("Export step finish: {Step} ({ElapsedMs} ms)", "Build middleware pipeline", middlewareTimer.ElapsedMilliseconds);

            var walker = new DxpWalker(logger, options?.Progress);
            walker.Accept(document, wrapped);
            logger?.LogDebug("Export step finish: {Step} ({ElapsedMs} ms)", "Run walker (document)", runTimer.ElapsedMilliseconds);
            return walker;
        }
        catch (Exception ex)
        {
            logger?.LogDebug(ex, "Export step failed: {Step} ({ElapsedMs} ms)", "Run walker (document)", runTimer.ElapsedMilliseconds);
            throw;
        }
    }

    private static IReadOnlyList<string> RunMergeLoop(
        IDxpMergeRecordCursor cursor,
        DxpFieldEval eval,
        Func<string> outputFactory)
    {
        var results = new List<string>();

        eval.Context.ResetMergeSequence();
        eval.Context.SetMergeSequence(1);

        if (!cursor.HasCurrent && !cursor.MoveNext())
            return results;

        while (cursor.HasCurrent)
        {
            eval.Context.ResetForRecord();
            var output = outputFactory();

            var action = eval.Context.ConsumeMergeRecordAction();
            if (action != DxpMergeRecordAction.SkipOutput)
            {
                results.Add(output);
                eval.Context.IncrementMergeSequence();
            }

            if (action == DxpMergeRecordAction.SkipOutput)
            {
                if (!cursor.HasCurrent)
                    break;
                continue;
            }

            if (action == DxpMergeRecordAction.Advance)
            {
                if (!cursor.HasCurrent)
                    break;
                continue;
            }

            if (!cursor.MoveNext())
                break;
        }

        return results;
    }

    private static DxpIVisitor WrapWithFieldEvalMiddleware(DxpIVisitor visitor, DxpExportOptions? options, ILogger? logger)
    {
        if (visitor is DocxportNet.Visitors.Docx.DxpDocxVisitor rebuildingVisitor)
            rebuildingVisitor.ConfigureSimplification(options?.DocxSimplification);
        var mode = options?.FieldEvalMode ?? DxpFieldEvalExportMode.Evaluate;
        var preserveDocxFields = visitor is DocxportNet.Visitors.Docx.DxpDocxVisitor docxVisitor &&
            (options?.DocxFieldPolicy == DxpDocxFieldPolicy.Preserve ||
             (options?.DocxFieldPolicy == null && !docxVisitor.HasCallerSuppliedFieldEval &&
              options?.HasExplicitFieldEvalMode != true));
        if (visitor is DxpIFieldEvalProvider provider && mode != DxpFieldEvalExportMode.None)
        {
            return DxpVisitorMiddleware.Chain(
                visitor,
                next => mode == DxpFieldEvalExportMode.Cache
                    ? DxpFieldEvalMiddleware.CreateCachedFieldMiddleware(
                        next,
                        provider.FieldEval,
                        includeCustomProperties: true,
                        logger: logger,
                        options: new DxpCachedFieldMiddlewareOptions {
                            EvaluateDateTimeFields = options?.EvaluateDateTimeFieldsInCacheMode == true
                        })
                    : DxpFieldEvalMiddleware.CreateEvaluatedFieldMiddleware(
                        next,
                        provider.FieldEval,
                        includeCustomProperties: true,
                        logger: logger,
                        options: new DxpEvaluateFieldMiddlewareOptions {
                            PreserveLayoutDependentFields = visitor is DxpIPreserveLayoutFields,
                            PreserveReferenceFields = preserveDocxFields,
                            EmitStructuredDatabaseResults = visitor is DxpIPreserveLayoutFields,
                            FieldEvaluationFilter = options?.FieldEvaluationFilter ??
                                (visitor is IDxpLayoutAwareFieldVisitor
                                    ? instruction => !DxpFieldInstructionClassifier.IsPageInstruction(instruction) &&
                                        !DxpFieldInstructionClassifier.TryGetDynamicPageRefName(instruction, out _) &&
                                        !DxpFieldInstructionClassifier.IsStyleRefInstruction(instruction) &&
                                        !DxpFieldInstructionClassifier.IsHyperlinkInstruction(instruction)
                                    : preserveDocxFields
                                    ? instruction =>
                                        !DxpFieldInstructionClassifier.IsIfInstruction(instruction) &&
                                        !DxpFieldInstructionClassifier.IsMergeFieldInstruction(instruction) &&
                                        !DxpFieldInstructionClassifier.IsDocPropertyInstruction(instruction) &&
                                        !DxpFieldInstructionClassifier.IsStandaloneDocumentPropertyInstruction(instruction)
                                    : null),
                        }),
                next => new DxpContextMiddleware(next, logger));
        }

        return DxpVisitorMiddleware.Chain(
            visitor,
            next => new DxpContextMiddleware(next, logger));
    }

    private static void DisposeVisitor(DxpIVisitor visitor)
    {
        if (visitor is IDisposable disposable)
            disposable.Dispose();
    }
}

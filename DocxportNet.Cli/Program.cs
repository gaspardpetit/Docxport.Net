using DocumentFormat.OpenXml.Packaging;
using DocxportNet;
using DocxportNet.API;
using DocxportNet.Fields;
using DocxportNet.Fields.Resolution;
using DocxportNet.Visitors.Html;
using DocxportNet.Visitors.Markdown;
using DocxportNet.Visitors.PlainText;
using DocxportNet.Visitors.Docx;
using DocxportNet.Visitors.Doc;
using DocxportNet.Visitors.Pdf;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Logging;
using System.Data.Common;
using System.Text.Json;

if (args.Length == 0 || args.Contains("--help") || args.Contains("-h"))
{
    PrintHelp();
    return;
}

if (args.Contains("--version") || args.Contains("-v"))
{
    Console.WriteLine(GetVersion());
    return;
}

string? inputPath = null;
string? outputPath = null;
string format = "markdown";
string? tracked = null;
bool plainOutput = false;
bool htmlDetectHeadings = true;
bool htmlParagraphMetadata = false;
bool showProgress = true;
bool formatExplicit = false;
bool simplify = false;
var simplification = new DxpDocxSimplificationOptions();
var cliVariables = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
var includePaths = new List<string>();
var fontDirectories = new List<string>();
var databaseConnections = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
string? varsPath = null;
LogLevel logLevel = LogLevel.Warning;
DxpFieldEvalExportMode? requestedFieldMode = null;

for (int i = 0; i < args.Length; i++)
{
    string arg = args[i];

    if (arg.StartsWith("--format=", StringComparison.OrdinalIgnoreCase))
    {
        format = arg[(arg.IndexOf('=') + 1)..];
        formatExplicit = true;
    }
    else if (arg.Equals("--format", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--format requires a value.");
            return;
        }
        format = args[++i];
        formatExplicit = true;
    }
    else if (arg.StartsWith("--tracked=", StringComparison.OrdinalIgnoreCase))
        tracked = arg[(arg.IndexOf('=') + 1)..];
    else if (arg.Equals("--tracked", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--tracked requires a value.");
            return;
        }
        tracked = args[++i];
    }
    else if (arg.Equals("--plain", StringComparison.OrdinalIgnoreCase))
        plainOutput = true;
    else if (arg.Equals("--html-no-headings", StringComparison.OrdinalIgnoreCase))
        htmlDetectHeadings = false;
    else if (arg.Equals("--html-paragraph-metadata", StringComparison.OrdinalIgnoreCase))
        htmlParagraphMetadata = true;
    else if (arg.Equals("--no-progress", StringComparison.OrdinalIgnoreCase))
        showProgress = false;
    else if (arg.Equals("--simplify", StringComparison.OrdinalIgnoreCase))
        simplify = true;
    else if (arg.Equals("--no-merge-runs", StringComparison.OrdinalIgnoreCase))
        simplification.MergeEquivalentRuns = false;
    else if (arg.Equals("--no-consolidate-text", StringComparison.OrdinalIgnoreCase))
        simplification.ConsolidateTextNodes = false;
    else if (arg.Equals("--remove-proof-errors", StringComparison.OrdinalIgnoreCase))
        simplification.RemoveProofErrors = true;
    else if (arg.Equals("--remove-no-proof", StringComparison.OrdinalIgnoreCase))
        simplification.RemoveNoProof = true;
    else if (arg.Equals("--remove-rsid-info", StringComparison.OrdinalIgnoreCase))
        simplification.RemoveRsidInfo = true;
    else if (arg.Equals("--remove-go-back-bookmark", StringComparison.OrdinalIgnoreCase))
        simplification.RemoveGoBackBookmark = true;
    else if (arg.StartsWith("--fields=", StringComparison.OrdinalIgnoreCase))
        requestedFieldMode = ParseFieldMode(arg[(arg.IndexOf('=') + 1)..]);
    else if (arg.Equals("--fields", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--fields requires a value.");
            return;
        }
        requestedFieldMode = ParseFieldMode(args[++i]);
    }
    else if (arg.StartsWith("--vars=", StringComparison.OrdinalIgnoreCase))
        varsPath = arg[(arg.IndexOf('=') + 1)..];
    else if (arg.StartsWith("--include-path=", StringComparison.OrdinalIgnoreCase))
        includePaths.Add(arg[(arg.IndexOf('=') + 1)..]);
    else if (arg.StartsWith("--font-dir=", StringComparison.OrdinalIgnoreCase))
        fontDirectories.Add(arg[(arg.IndexOf('=') + 1)..]);
    else if (arg.Equals("--font-dir", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--font-dir requires a directory path.");
            return;
        }
        fontDirectories.Add(args[++i]);
    }
    else if (arg.Equals("--include-path", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--include-path requires a directory path.");
            return;
        }
        includePaths.Add(args[++i]);
    }
    else if (arg.StartsWith("--database=", StringComparison.OrdinalIgnoreCase))
    {
        if (!TryAddDatabase(arg[(arg.IndexOf('=') + 1)..], databaseConnections, out string? error))
        {
            Console.Error.WriteLine(error);
            return;
        }
    }
    else if (arg.Equals("--database", StringComparison.OrdinalIgnoreCase))
    {
        string? error = null;
        if (i + 1 >= args.Length || !TryAddDatabase(args[++i], databaseConnections, out error))
        {
            Console.Error.WriteLine(error ?? "--database requires a SQL Server connection string or LABEL=CONNECTION_STRING.");
            return;
        }
    }
    else if (arg.Equals("--vars", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--vars requires a file path.");
            return;
        }
        varsPath = args[++i];
    }
    else if (arg.StartsWith("-D", StringComparison.Ordinal))
    {
        var spec = arg.Length > 2 && arg[2] == '=' ? arg[3..] : arg[2..];
        if (string.IsNullOrWhiteSpace(spec))
        {
            if (i + 1 >= args.Length)
            {
                Console.Error.WriteLine("-D requires name=value.");
                return;
            }
            spec = args[++i];
        }

        var equals = spec.IndexOf('=');
        if (equals <= 0)
        {
            Console.Error.WriteLine("-D requires name=value.");
            return;
        }
        var name = spec[..equals].Trim();
        var value = spec[(equals + 1)..];
        if (string.IsNullOrWhiteSpace(name))
        {
            Console.Error.WriteLine("-D requires name=value.");
            return;
        }
        cliVariables[name] = value;
    }
    else if (arg.StartsWith("--output=", StringComparison.OrdinalIgnoreCase))
        outputPath = arg[(arg.IndexOf('=') + 1)..];
    else if (arg.Equals("--output", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--output requires a value.");
            return;
        }
        outputPath = args[++i];
    }
    else if (arg.StartsWith("-o=", StringComparison.OrdinalIgnoreCase))
        outputPath = arg[(arg.IndexOf('=') + 1)..];
    else if (arg.Equals("-o", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("-o requires a value.");
            return;
        }
        outputPath = args[++i];
    }
    else if (arg.StartsWith("--log-level=", StringComparison.OrdinalIgnoreCase))
        logLevel = ParseLogLevel(arg[(arg.IndexOf('=') + 1)..]);
    else if (arg.Equals("--log-level", StringComparison.OrdinalIgnoreCase))
    {
        if (i + 1 >= args.Length)
        {
            Console.Error.WriteLine("--log-level requires a value.");
            return;
        }
        logLevel = ParseLogLevel(args[++i]);
    }
    else if (arg.Equals("--log", StringComparison.OrdinalIgnoreCase))
        logLevel = LogLevel.Information;
    else if (arg.StartsWith("-", StringComparison.Ordinal))
    {
        Console.Error.WriteLine($"Unknown option: {arg}");
        return;
    }
    else if (inputPath is null)
        inputPath = arg;
}

if (simplify)
{
    if (formatExplicit && !format.Equals("docx", StringComparison.OrdinalIgnoreCase))
        SimplificationError("--simplify requires DOCX output.");
    else if (tracked != null || requestedFieldMode.HasValue || plainOutput || !htmlDetectHeadings
        || htmlParagraphMetadata || varsPath != null || cliVariables.Count > 0 || includePaths.Count > 0
        || databaseConnections.Count > 0 || fontDirectories.Count > 0)
        SimplificationError("--simplify cannot be combined with export options for fields, tracked changes, HTML, plain output, or PDF fonts.");
    else
        SimplifyDocx(inputPath, outputPath, simplification);
    return;
}

if (!simplification.MergeEquivalentRuns || !simplification.ConsolidateTextNodes
    || simplification.RemoveProofErrors || simplification.RemoveNoProof
    || simplification.RemoveRsidInfo || simplification.RemoveGoBackBookmark)
{
    SimplificationError("DOCX cleanup options require --simplify.");
    return;
}

if (string.IsNullOrWhiteSpace(inputPath))
{
    Console.Error.WriteLine("Input DOC or DOCX path is required.");
    PrintHelp();
    return;
}

if (!File.Exists(inputPath))
{
    Console.Error.WriteLine($"Input file not found: {inputPath}");
    return;
}

foreach (string directory in fontDirectories)
{
    if (string.IsNullOrWhiteSpace(directory) || !Directory.Exists(directory))
    {
        Console.Error.WriteLine($"Font directory not found: {directory}");
        return;
    }
}

DxpTrackedChangeMode trackedMode = ParseTrackedChangeMode(tracked ?? "accept");
DxpFieldEvalExportMode fieldMode = requestedFieldMode ?? DxpFieldEvalExportMode.Cache;

if (!formatExplicit && !string.IsNullOrWhiteSpace(outputPath))
{
    string ext = Path.GetExtension(outputPath).ToLowerInvariant();
    if (ext is ".html" or ".htm")
        format = "html";
    else if (ext is ".md" or ".markdown")
        format = "markdown";
    else if (ext is ".txt")
        format = "text";
    else if (ext is ".docx")
        format = "docx";
    else if (ext is ".doc")
        format = "doc";
    else if (ext is ".pdf")
        format = "pdf";
    else if (ext is ".json")
        format = "metadata";
}

if (fontDirectories.Count > 0 && !format.Equals("pdf", StringComparison.OrdinalIgnoreCase))
{
    Console.Error.WriteLine("--font-dir is only supported for PDF export.");
    return;
}

if ((!htmlDetectHeadings || htmlParagraphMetadata) && !format.Equals("html", StringComparison.OrdinalIgnoreCase))
{
    Console.Error.WriteLine("--html-no-headings and --html-paragraph-metadata require HTML export.");
    return;
}

switch (format.ToLowerInvariant())
{
    case "metadata":
        ExportMetadata(inputPath, outputPath);
        break;
    case "markdown":
    case "md":
        ExportMarkdown(inputPath, outputPath, trackedMode, plainOutput, fieldMode, varsPath, cliVariables, includePaths, databaseConnections, logLevel, showProgress);
        break;
    case "html":
        ExportHtml(inputPath, outputPath, trackedMode, plainOutput, htmlDetectHeadings, htmlParagraphMetadata, fieldMode, varsPath, cliVariables, includePaths, databaseConnections, logLevel, showProgress);
        break;
    case "text":
    case "txt":
        if (plainOutput)
            Console.Error.WriteLine("Warning: --plain is only supported for markdown/html; ignoring.");
        ExportPlainText(inputPath, outputPath, trackedMode, fieldMode, varsPath, cliVariables, includePaths, databaseConnections, logLevel, showProgress);
        break;
    case "docx":
        if (plainOutput)
            Console.Error.WriteLine("Warning: --plain is only supported for markdown/html; ignoring.");
        ExportDocx(inputPath, outputPath, fieldMode, varsPath, cliVariables, includePaths, databaseConnections, logLevel, showProgress);
        break;
    case "doc":
        ExportDoc(inputPath, outputPath, fieldMode, varsPath, cliVariables, includePaths, databaseConnections, logLevel, showProgress);
        break;
    case "pdf":
        if (plainOutput)
            Console.Error.WriteLine("Warning: --plain is only supported for markdown/html; ignoring.");
        ExportPdf(inputPath, outputPath, fieldMode, varsPath, cliVariables, includePaths, databaseConnections, fontDirectories, logLevel, showProgress);
        break;
    default:
        Console.Error.WriteLine($"Unknown format '{format}'. Expected markdown|html|text|docx|doc|pdf|metadata.");
        PrintHelp();
        break;
}

static void SimplifyDocx(string? inputPath, string? outputPath, DxpDocxSimplificationOptions options)
{
    if (string.IsNullOrWhiteSpace(inputPath) ||
        !string.Equals(Path.GetExtension(inputPath), ".docx", StringComparison.OrdinalIgnoreCase))
    {
        SimplificationError("--simplify requires a .docx input path.");
        return;
    }

    outputPath ??= Path.ChangeExtension(inputPath, ".simplified.docx");
    if (!string.Equals(Path.GetExtension(outputPath), ".docx", StringComparison.OrdinalIgnoreCase))
    {
        SimplificationError("--simplify requires a .docx output path.");
        return;
    }

    try
    {
        string source = Path.GetFullPath(inputPath);
        string destination = Path.GetFullPath(outputPath);
        var comparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (string.Equals(source, destination, comparison))
        {
            SimplificationError("Use a different output path to preserve the input.");
            return;
        }

        var result = DxpDocxSimplifier.Simplify(File.ReadAllBytes(source), options);
        string directory = Path.GetDirectoryName(destination)!;
        Directory.CreateDirectory(directory);
        // Replace the directory entry only after writing a complete document.
        string temporaryPath = Path.Combine(directory, Path.GetRandomFileName());
        var temporaryFile = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write);
        try
        {
            using (temporaryFile)
                temporaryFile.Write(result.DocumentBytes);
            File.Move(temporaryPath, destination, overwrite: true);
        }
        finally
        {
            File.Delete(temporaryPath);
        }

        var report = result.Report;
        Console.WriteLine($"Wrote simplified DOCX to {outputPath}");
        Console.WriteLine($"Changed {report.PartsChanged} parts, merged {report.RunsMerged} runs and {report.TextNodesMerged} text nodes.");
        Console.WriteLine($"Removed {report.ProofErrorsRemoved} proofing markers, {report.NoProofRemoved} noProof declarations, " +
            $"{report.RsidAttributesRemoved} RSID attributes, {report.RsidElementsRemoved} RSID elements, " +
            $"and {report.GoBackBookmarksRemoved} _GoBack bookmark pairs.");
    }
    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException
        or OpenXmlPackageException or FileFormatException or System.Xml.XmlException)
    {
        SimplificationError($"Could not simplify the DOCX. {ex.Message}");
    }
}

static void SimplificationError(string message)
{
    Console.Error.WriteLine(message);
    Environment.ExitCode = 1;
}

static void ExportMetadata(string inputPath, string? outputPath)
{
    var metadata = DxpMetadata.Inspect(inputPath);
    string json = JsonSerializer.Serialize(metadata, new JsonSerializerOptions(JsonSerializerDefaults.Web) {
        WriteIndented = true
    });
    if (outputPath is null)
        Console.WriteLine(json);
    else
        File.WriteAllText(outputPath, json + Environment.NewLine);
}

static void ExportDoc(string inputPath, string? outputPath, DxpFieldEvalExportMode fieldMode,
    string? varsPath, IReadOnlyDictionary<string, string> cliVariables, IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections,
    LogLevel logLevel, bool showProgress)
{
    string output = outputPath ?? Path.Combine(
        Path.GetDirectoryName(inputPath) ?? string.Empty,
        $"{Path.GetFileNameWithoutExtension(inputPath)}.plain.doc");
    using var loggerFactory = CreateLoggerFactory(logLevel);
    var logger = loggerFactory.CreateLogger("docxport");
    var visitor = new DxpDocVisitor(logger);
    ApplyFieldContext(visitor, varsPath, cliVariables, includePaths, databaseConnections);
    DxpExport.ExportToFile(inputPath, visitor, output,
        CreateExportOptions(fieldMode, showProgress), logger);
    Console.WriteLine($"Wrote DOC to {output}");
}

static void ExportDocx(
    string inputPath,
    string? outputPath,
    DxpFieldEvalExportMode fieldMode,
    string? varsPath,
    IReadOnlyDictionary<string, string> cliVariables,
    IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections,
    LogLevel logLevel,
    bool showProgress)
{
    string output = outputPath ?? Path.Combine(
        Path.GetDirectoryName(inputPath) ?? string.Empty,
        $"{Path.GetFileNameWithoutExtension(inputPath)}.resolved.docx");
    using var loggerFactory = CreateLoggerFactory(logLevel);
    var logger = loggerFactory.CreateLogger("docxport");
    var visitor = new DxpDocxVisitor(logger);
    ApplyFieldContext(visitor, varsPath, cliVariables, includePaths, databaseConnections);
    var exportOptions = CreateExportOptions(fieldMode, showProgress);
    DxpExport.ExportToFile(inputPath, visitor, output, exportOptions, logger);
    Console.WriteLine($"Wrote DOCX to {output}");
}

static void ExportPdf(
    string inputPath,
    string? outputPath,
    DxpFieldEvalExportMode fieldMode,
    string? varsPath,
    IReadOnlyDictionary<string, string> cliVariables,
    IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections,
    IReadOnlyList<string> fontDirectories,
    LogLevel logLevel, bool showProgress)
{
    string output = outputPath ?? Path.ChangeExtension(inputPath, ".pdf");
    IDxpPdfFontProvider provider;
    IReadOnlyCollection<string> availableFamilies;
    if (fontDirectories.Count == 0)
    {
        var systemProvider = new DxpSystemPdfFontProvider();
        provider = systemProvider;
        availableFamilies = systemProvider.Families;
        DxpPdfFonts.Configure(provider, fallbackToSystem: true);
    }
    else
    {
        var directoryProvider = new DxpDirectoryPdfFontProvider(fontDirectories);
        if (directoryProvider.FaceCount == 0)
        {
            Console.Error.WriteLine("No supported OpenType font faces found in --font-dir.");
            Environment.ExitCode = 1;
            return;
        }
        provider = directoryProvider;
        availableFamilies = directoryProvider.Families;
        DxpPdfFonts.Configure(provider, fallbackToSystem: true);
    }
    using var loggerFactory = CreateLoggerFactory(logLevel);
    var logger = loggerFactory.CreateLogger("docxport");
    var visitor = new DxpFlowPdfVisitor(availableFontFamilies: availableFamilies,
        fontProvider: provider);
    ApplyFieldContext(visitor, varsPath, cliVariables, includePaths, databaseConnections);
    DxpExport.ExportToFile(inputPath, visitor, output,
        CreateExportOptions(fieldMode, showProgress), logger);
    Console.WriteLine($"Wrote PDF to {output}");
}

static void ExportMarkdown(
    string inputPath,
    string? outputPath,
    DxpTrackedChangeMode trackedMode,
    bool plainOutput,
    DxpFieldEvalExportMode fieldMode,
    string? varsPath,
    IReadOnlyDictionary<string, string> cliVariables,
    IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections,
    LogLevel logLevel,
    bool showProgress)
{
    var config = plainOutput ? DxpMarkdownVisitorConfig.CreatePlainConfig() : DxpMarkdownVisitorConfig.CreateRichConfig();
    config = config with { TrackedChangeMode = trackedMode };

    string output = outputPath ?? Path.ChangeExtension(inputPath, plainOutput ? ".plain.md" : ".md");
    using var loggerFactory = CreateLoggerFactory(logLevel);
    var logger = loggerFactory.CreateLogger("docxport");
    var visitor = new DxpMarkdownVisitor(config, logger);
    ApplyFieldContext(visitor, varsPath, cliVariables, includePaths, databaseConnections);
    var exportOptions = CreateExportOptions(fieldMode, showProgress);
    DxpExport.ExportToFile(inputPath, visitor, output, exportOptions, logger);
    Console.WriteLine($"Wrote Markdown to {output}");
}

static void ExportHtml(
    string inputPath,
    string? outputPath,
    DxpTrackedChangeMode trackedMode,
    bool plainOutput,
    bool detectHeadings,
    bool paragraphMetadata,
    DxpFieldEvalExportMode fieldMode,
    string? varsPath,
    IReadOnlyDictionary<string, string> cliVariables,
    IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections,
    LogLevel logLevel,
    bool showProgress)
{
    var config = (plainOutput ? DxpHtmlVisitorConfig.CreatePlainConfig() : DxpHtmlVisitorConfig.CreateRichConfig()) with {
        TrackedChangeMode = trackedMode,
        DetectHeadings = detectHeadings,
        EmitParagraphMetadata = paragraphMetadata,
    };
    string output = outputPath ?? Path.ChangeExtension(inputPath, trackedMode == DxpTrackedChangeMode.RejectChanges ? ".reject.html" : ".html");
    using var loggerFactory = CreateLoggerFactory(logLevel);
    var logger = loggerFactory.CreateLogger("docxport");
    var visitor = new DxpHtmlVisitor(config, logger);
    ApplyFieldContext(visitor, varsPath, cliVariables, includePaths, databaseConnections);
    var exportOptions = CreateExportOptions(fieldMode, showProgress);
    DxpExport.ExportToFile(inputPath, visitor, output, exportOptions, logger);
    Console.WriteLine($"Wrote HTML to {output}");
}

static void ExportPlainText(
    string inputPath,
    string? outputPath,
    DxpTrackedChangeMode trackedMode,
    DxpFieldEvalExportMode fieldMode,
    string? varsPath,
    IReadOnlyDictionary<string, string> cliVariables,
    IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections,
    LogLevel logLevel,
    bool showProgress)
{
    var textMode = trackedMode == DxpTrackedChangeMode.RejectChanges
        ? DxpPlainTextTrackedChangeMode.RejectChanges
        : DxpPlainTextTrackedChangeMode.AcceptChanges;
    var config = new DxpPlainTextVisitorConfig { TrackedChangeMode = textMode };
    string output = outputPath ?? Path.ChangeExtension(inputPath, textMode == DxpPlainTextTrackedChangeMode.RejectChanges ? ".reject.txt" : ".txt");
    using var loggerFactory = CreateLoggerFactory(logLevel);
    var logger = loggerFactory.CreateLogger("docxport");
    var visitor = new DxpPlainTextVisitor(config, logger);
    ApplyFieldContext(visitor, varsPath, cliVariables, includePaths, databaseConnections);
    var exportOptions = CreateExportOptions(fieldMode, showProgress);
    DxpExport.ExportToFile(inputPath, visitor, output, exportOptions, logger);
    Console.WriteLine($"Wrote text to {output}");
}

static DxpTrackedChangeMode ParseTrackedChangeMode(string value)
{
    return value.ToLowerInvariant() switch {
        "accept" => DxpTrackedChangeMode.AcceptChanges,
        "reject" => DxpTrackedChangeMode.RejectChanges,
        "inline" => DxpTrackedChangeMode.InlineChanges,
        "split" => DxpTrackedChangeMode.SplitChanges,
        _ => DxpTrackedChangeMode.AcceptChanges
    };
}

static DxpExportOptions CreateExportOptions(DxpFieldEvalExportMode fieldMode, bool showProgress)
{
    return new DxpExportOptions {
        FieldEvalMode = fieldMode,
        // Keep redirected stderr machine-readable and avoid paying for the
        // paragraph-counting pre-pass when no progress can be displayed.
        Progress = !showProgress || Console.IsErrorRedirected ? null : new DxpCliProgress()
    };
}

static LogLevel ParseLogLevel(string value)
{
    return value.ToLowerInvariant() switch {
        "trace" => LogLevel.Trace,
        "debug" => LogLevel.Debug,
        "info" => LogLevel.Information,
        "information" => LogLevel.Information,
        "warn" => LogLevel.Warning,
        "warning" => LogLevel.Warning,
        "error" => LogLevel.Error,
        "critical" => LogLevel.Critical,
        "none" => LogLevel.None,
        _ => LogLevel.Warning
    };
}

static DxpFieldEvalExportMode ParseFieldMode(string value)
{
    return value.ToLowerInvariant() switch {
        "none" => DxpFieldEvalExportMode.None,
        "evaluate" => DxpFieldEvalExportMode.Evaluate,
        "cache" => DxpFieldEvalExportMode.Cache,
        _ => DxpFieldEvalExportMode.Cache
    };
}

static ILoggerFactory CreateLoggerFactory(LogLevel minimumLevel)
{
    return LoggerFactory.Create(builder => {
        builder
            .SetMinimumLevel(minimumLevel)
            .AddSimpleConsole(options => {
                options.SingleLine = true;
                options.TimestampFormat = "HH:mm:ss ";
                options.UseUtcTimestamp = false;
            });
    });
}

static void PrintHelp()
{
    Console.WriteLine($"""
docxport ({GetVersion()})
Usage: docxport <input.doc|input.docx> [--format=markdown|html|text|docx|doc|pdf|metadata] [--tracked=accept|reject|inline|split] [--plain] [--html-no-headings] [--html-paragraph-metadata] [--fields=evaluate|cache|none] [--no-progress] [-o|--output=path] [--vars=path] [-D name=value] [--include-path=directory] [--font-dir=directory] [--database=[LABEL=]CONNECTION_STRING]
       docxport <input.docx> --simplify [-o|--output=path] [cleanup options]

Options:
  --format=...   Output format (default: markdown); metadata emits JSON to stdout unless -o is supplied.
                DOC to DOCX and DOCX to DOC are supported; binary DOC fidelity varies by feature.
                If --format is omitted, the format is inferred from -o/--output extension (.md/.html/.txt/.docx/.doc/.pdf/.json).
  --tracked=...  Tracked change mode (accept, reject, inline, split). Plain text supports accept/reject.
    --plain        Plain output for markdown/html (minimal styling/features)
  --html-no-headings  Emit HTML headings as paragraphs while retaining heading metadata.
  --html-paragraph-metadata  Emit paragraph style and numbering attributes in HTML.
    --fields=...   Field result mode (evaluate, cache, none). Default: cache.
  -o, --output=...  Output path; without it DOCX writes <name>.resolved.docx, DOC writes
                  <name>.plain.doc, PDF writes <name>.pdf, metadata writes JSON to stdout, and text formats
                  write beside the input with their selected extension.
  --vars=...     Load DOCVARIABLE values from a JSON or INI file.
  -D name=value  Define a DOCVARIABLE (repeatable). CLI values override --vars.
  --include-path=...  Allow and search this directory for INCLUDETEXT DOCX/HTML files (repeatable).
  --font-dir=...      Search this directory for PDF fonts before installed fonts (repeatable).
  --database=...  Configure a default SQL Server connection string, or LABEL=CONNECTION_STRING
                  to map a DATABASE field's \d source (repeatable). LABEL matches the full source,
                  filename, or filename without extension; * explicitly denotes the fallback.
  --log          Enable info-level logging to stderr.
  --log-level=...  Set log level (trace|debug|info|warn|error|critical|none).
  --no-progress  Disable the interactive progress bar and paragraph-counting pre-pass.
  -v, --version  Show CLI version
  -h, --help     Show this help

DOCX cleanup:
  --simplify                 Consolidate eligible runs and text nodes in a copy of the DOCX.
                             Defaults to <name>.simplified.docx beside the input.
  --no-merge-runs            Keep eligible adjacent runs separate.
  --no-consolidate-text      Keep eligible adjacent text nodes separate.
  --remove-proof-errors     Remove spelling and grammar range markers.
  --remove-no-proof         Remove noProof declarations in runs and styles.
  --remove-rsid-info        Remove RSID editing-session metadata.
  --remove-go-back-bookmark Remove complete _GoBack bookmark pairs.
""");
}

static string GetVersion()
{
    var attr = typeof(Program).Assembly
        .GetCustomAttributes(typeof(System.Reflection.AssemblyInformationalVersionAttribute), false)
        .OfType<System.Reflection.AssemblyInformationalVersionAttribute>()
        .FirstOrDefault();
    return attr?.InformationalVersion ?? "unknown";
}

static void ApplyFieldContext(
    DxpIVisitor visitor,
    string? varsPath,
    IReadOnlyDictionary<string, string> cliVariables,
    IReadOnlyList<string> includePaths,
    IReadOnlyDictionary<string, string> databaseConnections)
{
    if (visitor is not DxpIFieldEvalProvider provider)
        return;

    var context = provider.FieldEval.Context;
    var fileVars = LoadVariables(varsPath);
    foreach (var kvp in fileVars)
        context.SetDocVariable(kvp.Key, kvp.Value);
    foreach (var kvp in cliVariables)
        context.SetDocVariable(kvp.Key, kvp.Value);
    if (includePaths.Count > 0)
        context.IncludeTextResolver = new DxpFileSystemIncludeTextResolver(includePaths);
    if (databaseConnections.Count > 0)
    {
        context.DatabaseProvider = new DxpDbConnectionDatabaseFieldProvider((request, _) => {
            string connectionString = SelectDatabaseConnection(request, databaseConnections);
            return Task.FromResult<DbConnection>(new SqlConnection(connectionString));
        });
    }
}

static bool TryAddDatabase(
    string specification,
    IDictionary<string, string> connections,
    out string? error)
{
    if (TryParseConnectionString(specification, out string defaultConnection))
    {
        connections["*"] = defaultConnection;
        error = null;
        return true;
    }

    int equals = specification.IndexOf('=');
    if (equals <= 0 || equals == specification.Length - 1)
    {
        error = "--database requires a SQL Server connection string or LABEL=CONNECTION_STRING.";
        return false;
    }

    string label = specification[..equals].Trim();
    string connectionString = specification[(equals + 1)..].Trim();
    if (label.Length == 0 || !TryParseConnectionString(connectionString, out string validatedConnection))
    {
        error = "--database requires a valid SQL Server connection string, optionally prefixed with LABEL=.";
        return false;
    }

    connections[label] = validatedConnection;
    error = null;
    return true;
}

static bool TryParseConnectionString(string value, out string connectionString)
{
    try
    {
        var builder = new SqlConnectionStringBuilder(value.Trim());
        if (builder.Count == 0)
        {
            connectionString = string.Empty;
            return false;
        }
        connectionString = builder.ConnectionString;
        return true;
    }
    catch (ArgumentException)
    {
        connectionString = string.Empty;
        return false;
    }
}

static string SelectDatabaseConnection(
    DxpDatabaseRequest request,
    IReadOnlyDictionary<string, string> connections)
{
    string? source = request.DataSource;
    if (!string.IsNullOrWhiteSpace(source))
    {
        if (connections.TryGetValue(source, out string? exact))
            return exact;

        string normalized = source.Replace('\\', Path.DirectorySeparatorChar)
            .Replace('/', Path.DirectorySeparatorChar);
        string filename = Path.GetFileName(normalized);
        if (connections.TryGetValue(filename, out string? byFilename))
            return byFilename;

        string stem = Path.GetFileNameWithoutExtension(filename);
        if (connections.TryGetValue(stem, out string? byStem))
            return byStem;
    }

    if (connections.TryGetValue("*", out string? fallback))
        return fallback;

    throw new InvalidOperationException(
        $"No --database mapping matches DATABASE source '{source ?? "<none>"}', and no '*' fallback was configured.");
}

static Dictionary<string, string> LoadVariables(string? varsPath)
{
    var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    if (string.IsNullOrWhiteSpace(varsPath))
        return result;
    if (!File.Exists(varsPath))
    {
        Console.Error.WriteLine($"Variables file not found: {varsPath}");
        return result;
    }

    var ext = Path.GetExtension(varsPath).ToLowerInvariant();
    try
    {
        if (ext == ".json")
            return LoadVariablesFromJson(varsPath);
        if (ext == ".ini")
            return LoadVariablesFromIni(varsPath);
        Console.Error.WriteLine($"Unsupported vars file extension '{ext}'. Use .json or .ini.");
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Failed to load vars file: {ex.Message}");
    }

    return result;
}

static Dictionary<string, string> LoadVariablesFromJson(string path)
{
    var json = File.ReadAllText(path);
    var data = JsonSerializer.Deserialize<Dictionary<string, string>>(json);
    return data ?? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
}

static Dictionary<string, string> LoadVariablesFromIni(string path)
{
    var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    foreach (var rawLine in File.ReadAllLines(path))
    {
        var line = rawLine.Trim();
        if (line.Length == 0 || line.StartsWith("#", StringComparison.Ordinal) || line.StartsWith(";", StringComparison.Ordinal))
            continue;
        var idx = line.IndexOf('=');
        if (idx <= 0)
            continue;
        var key = line[..idx].Trim();
        var value = line[(idx + 1)..].Trim();
        if (key.Length == 0)
            continue;
        result[key] = value;
    }
    return result;
}

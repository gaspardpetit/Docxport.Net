using DocxportNet.API;
using DocumentFormat.OpenXml.Packaging;
using DocxportNet.Fields.Eval;
using DocxportNet.Fields.Resolution;
using Microsoft.Extensions.Logging;
using System.Globalization;

namespace DocxportNet.Fields;

public sealed class DxpFieldEval
{
    private const string RefNotFoundError = "Error! Reference source not found.";
    private const string DocVariableMissingError = "Error! No document variable supplied.";
    private const string DocPropertyUnknownError = "Error! Unknown document property name.";
    private readonly DxpFieldParser _parser = new();
    private readonly DxpFieldFormatter _formatter = new();
    private readonly DxpFieldEvalDelegates _delegates;
    private readonly DxpFieldEvalOptions _options;
    private readonly IDxpFieldValueResolver _resolver;
    private readonly DxpAutoNumberResolver _autoNumbers;
    private readonly ILogger? _logger;
    private sealed record DxpPromptFieldSpec(
        string MemoryKey,
        string? PromptText,
        string? DefaultText,
        bool HasDefault,
        bool AskOnce,
        string? CachedText,
        string? PriorResponseText,
        bool HasPriorResponse);
    private sealed record DxpPromptResolution(
        string Text,
        DxpFieldEvalStatus Status,
        bool RememberForAskOnce,
        bool RememberAsPriorResponse);

    public DxpFieldEvalContext Context { get; } = new();
    internal DxpFieldEvalOptions Options => _options;

    public DxpFieldEval(DxpFieldEvalDelegates? delegates = null, DxpFieldEvalOptions? options = null, ILogger? logger = null)
    {
        _delegates = delegates ?? new DxpFieldEvalDelegates();
        _options = options ?? new DxpFieldEvalOptions();
        _logger = logger;
        _autoNumbers = new DxpAutoNumberResolver(Context);
        _resolver = new DxpChainedFieldValueResolver(
            new DxpContextFieldValueResolver(),
            new DxpDelegateFieldValueResolver(_delegates)
        );
    }

    public async Task<DxpFieldEvalResult> EvalAsync(
        DxpFieldInstruction instruction,
        DxpIDocumentContext? documentContext = null,
        CancellationToken cancellationToken = default)
    {
        _ = cancellationToken;
        _ = _delegates;
        try
        {
            if (_logger?.IsEnabled(LogLevel.Debug) == true)
                _logger.LogDebug("Evaluating field instruction '{Instruction}'.", instruction.InstructionText);

            var parse = _parser.Parse(instruction.InstructionText);
            if (!parse.Success)
            {
                _logger?.LogError("Field parse failed for instruction '{Instruction}'.", instruction.InstructionText);
                if (_options.ErrorOnUnsupported)
                {
                    return new DxpFieldEvalResult(
                        DxpFieldEvalStatus.Failed,
                        null,
                        new InvalidOperationException("Field parse failed."));
                }

                return FallbackToCacheOrSkip(instruction);
            }

            if (parse.Ast.FieldType != null &&
                string.IsNullOrWhiteSpace(parse.Ast.ArgumentsText) &&
                !IsKnownFieldType(parse.Ast.FieldType) &&
                DxpFieldInstructionClassifier.TryGetImplicitRefName(
                    instruction.InstructionText,
                    Context,
                    out string implicitBookmark))
            {
                string normalized = DxpFieldInstructionClassifier.RewriteImplicitRefInstruction(
                    instruction.InstructionText,
                    implicitBookmark);
                parse = _parser.Parse(normalized);
            }

            if (parse.Ast.FieldType != null)
            {
                string fieldType = parse.Ast.FieldType;
                bool knownFieldType = IsKnownFieldType(fieldType);
                var autoNumber = _autoNumbers.Resolve(instruction.InstructionText, documentContext);
                if (autoNumber.Handled)
                {
                    _logger?.LogInformation("Resolved field '{FieldType}'.", fieldType);
                    return new DxpFieldEvalResult(DxpFieldEvalStatus.Resolved, autoNumber.Text);
                }
                if (fieldType.Equals("IF", StringComparison.OrdinalIgnoreCase))
                {
                    var ifResult = await EvalIfAsync(parse.Ast, documentContext);
                    if (ifResult != null)
                        return ifResult;
                }
                else if (fieldType.Equals("COMPARE", StringComparison.OrdinalIgnoreCase))
                {
                    var compareResult = await EvalCompareAsync(parse.Ast, documentContext);
                    if (compareResult != null)
                        return compareResult;
                }
                else if (fieldType.Equals("SKIPIF", StringComparison.OrdinalIgnoreCase) ||
                    fieldType.Equals("NEXTIF", StringComparison.OrdinalIgnoreCase))
                {
                    bool skipOutput = fieldType.Equals("SKIPIF", StringComparison.OrdinalIgnoreCase);
                    var skipResult = await EvalSkipIfAsync(parse.Ast, skipOutput, documentContext);
                    if (skipResult != null)
                        return skipResult;
                }
                else if (fieldType.Equals("FILLIN", StringComparison.OrdinalIgnoreCase))
                {
                    return await EvalFillInAsync(instruction, parse.Ast, documentContext);
                }
                else if (fieldType.Equals("DOCVARIABLE", StringComparison.OrdinalIgnoreCase))
                {
                    return await EvalDocVariableAsync(instruction, parse.Ast, documentContext);
                }
                else
                {
                    var builtIn = await TryEvalBuiltInAsync(fieldType, parse.Ast, documentContext, cancellationToken);
                    if (builtIn.success)
                    {
                        string text;
                        if (fieldType.Equals("SET", StringComparison.OrdinalIgnoreCase) &&
                            parse.Ast.ArgumentsText != null &&
                            TokenizeArgs(parse.Ast.ArgumentsText) is { Count: > 0 } setTokens &&
                            Context.TryGetBookmarkNodes(setTokens[0], out var setNodes))
                        {
                            text = setNodes.ToPlainText();
                        }
                        else
                        {
                            text = fieldType.Equals("MERGEFIELD", StringComparison.OrdinalIgnoreCase)
                                ? FormatMergeField(builtIn.value, parse.Ast)
                                : _formatter.Format(builtIn.value, parse.Ast.FormatSpecs, Context);
                        }
                        _logger?.LogInformation("Resolved field '{FieldType}'.", fieldType);
                        return new DxpFieldEvalResult(DxpFieldEvalStatus.Resolved, text, Value: builtIn.value);
                    }
                    if (knownFieldType)
                    {
                        _logger?.LogInformation("Field '{FieldType}' not resolved; skipping.", fieldType);
                    }
                }
            }
            else
            {
                _logger?.LogWarning("Field instruction missing field type; skipping. Instruction='{Instruction}'.", instruction.InstructionText);
            }

            if (_options.ErrorOnUnsupported)
            {
                _logger?.LogError("Field evaluation not implemented for instruction '{Instruction}'.", instruction.InstructionText);
                return new DxpFieldEvalResult(
                    DxpFieldEvalStatus.Failed,
                    null,
                    new NotSupportedException("Field evaluation is not implemented yet."));
            }

            if (parse.Ast.FieldType != null && !IsKnownFieldType(parse.Ast.FieldType))
                _logger?.LogWarning("Unsupported field type '{FieldType}'; skipping.", parse.Ast.FieldType);
            return FallbackToCacheOrSkip(instruction);
        }
        catch (Exception ex)
        {
            _logger?.LogError(ex, "Field evaluation failed for instruction '{Instruction}'.", instruction.InstructionText);
            throw;
        }
    }

    private async Task<(bool success, DxpFieldValue value)> TryEvalBuiltInAsync(
        string fieldType,
        DxpFieldAst ast,
        DxpIDocumentContext? documentContext,
        CancellationToken cancellationToken)
    {
        var value = default(DxpFieldValue);
        switch (fieldType.ToUpperInvariant())
        {
            case "=":
                if (ast.ArgumentsText != null)
                {
                    char listSeparator = ResolveListSeparator();
                    var parser = new Expressions.DxpFormulaParser(ast.ArgumentsText, listSeparator);
                    var expr = parser.ParseExpression(requireEnd: true);
                    if (parser.HasError)
                    {
                        string errorText = DxpFieldEvalRules.GetFormulaErrorText(
                            Expressions.DxpFormulaEvalError.SyntaxError,
                            parser.ErrorToken);
                        value = new DxpFieldValue(errorText);
                        return (true, value);
                    }
                    var evaluator = new Expressions.DxpFormulaEvaluator(
                        Context,
                        instruction => EvalNestedFieldAsync(instruction, documentContext),
                        ResolveIdentifierValueAsync);
                    try
                    {
                        double result = await evaluator.EvaluateAsync(expr);
                        value = new DxpFieldValue(result);
                        if (_logger?.IsEnabled(LogLevel.Debug) == true)
                            _logger.LogDebug("Formula field evaluated to {Result}.", result);
                        return (true, value);
                    }
                    catch (Expressions.DxpFormulaEvalException ex)
                    {
                        string errorText = DxpFieldEvalRules.GetFormulaErrorText(ex.Error, ex.Token);
                        value = new DxpFieldValue(errorText);
                        return (true, value);
                    }
                }
                _logger?.LogWarning("Formula field '=' missing arguments.");
                return (false, value);
            case "DATE":
                value = new DxpFieldValue(Context.NowProvider());
                return (true, value);
            case "TIME":
                value = new DxpFieldValue(Context.NowProvider());
                return (true, value);
            case "CREATEDATE":
                if (Context.CreatedDate != null)
                {
                    value = new DxpFieldValue(Context.CreatedDate.Value);
                    return (true, value);
                }
                if (_logger?.IsEnabled(LogLevel.Debug) == true)
                    _logger.LogDebug("CREATEDATE not available in context.");
                return (false, value);
            case "SAVEDATE":
                if (Context.SavedDate != null)
                {
                    value = new DxpFieldValue(Context.SavedDate.Value);
                    return (true, value);
                }
                if (_logger?.IsEnabled(LogLevel.Debug) == true)
                    _logger.LogDebug("SAVEDATE not available in context.");
                return (false, value);
            case "PRINTDATE":
                value = new DxpFieldValue(Context.PrintDate ?? Context.NowProvider());
                return (true, value);
            case "SET":
                if (ast.ArgumentsText != null)
                {
                    var tokens = TokenizeArgs(ast.ArgumentsText);
                    if (tokens.Count > 0)
                    {
                        string name = tokens[0];
                        string rawValue = tokens.Count > 1 ? tokens[1] : string.Empty;
                        value = await ResolveValueWithTypeAsync(rawValue, documentContext);
                        string resolved = await ResolveValueAsync(rawValue, documentContext);
                        Context.SetBookmarkNodes(name, DxpFieldNodeBuffer.FromText(resolved));
                        Context.SetBookmarkValue(name, value);
                        return (true, value);
                    }
                }
                _logger?.LogWarning("SET field missing arguments.");
                return (false, value);
            case "REF":
                if (ast.ArgumentsText != null)
                {
                    var tokens = TokenizeArgs(ast.ArgumentsText);
                    if (tokens.Count > 0)
                    {
                        string bookmark = tokens[0];
                        bookmark = await ExpandNestedTextAsync(bookmark, documentContext);
                        var switches = ParseNonFormatSwitches(ast.RawText);
                        bool hasRefSwitches = HasRefSwitches(switches);
                        // The index resolver would read the SET bookmark's rendered nodes.
                        // Format the typed value directly for an ordinary reference.
                        if (!hasRefSwitches && ast.FormatSpecs.Count > 0 &&
                            Context.RefResolver is DxpRefIndexResolver &&
                            Context.TryGetBookmarkValue(bookmark, out var typedBookmark) &&
                            typedBookmark.Kind != DxpFieldValueKind.String)
                        {
                            return (true, typedBookmark);
                        }

                        if (Context.RefResolver != null)
                        {
                            var request = new DxpRefRequest(
                                Bookmark: bookmark,
                                Separator: switches.ContainsKey('d'),
                                Footnote: switches.ContainsKey('f'),
                                Hyperlink: switches.ContainsKey('h'),
                                ParagraphNumber: switches.ContainsKey('n'),
                                AboveBelow: switches.ContainsKey('p'),
                                RelativeParagraphNumber: switches.ContainsKey('r'),
                                SuppressNonNumeric: switches.ContainsKey('t'),
                                FullContextParagraphNumber: switches.ContainsKey('w'),
                                SeparatorText: switches.TryGetValue('d', out var sep) ? sep : null);

                            var record = await Context.RefResolver.ResolveAsync(request, Context, documentContext);
                            var result = record?.Format(request, Context);
                            if (result != null)
                            {
                                string text = result.Text ?? string.Empty;
                                if (request.SuppressNonNumeric)
                                    text = StripNonNumeric(text);
                                if (!string.IsNullOrWhiteSpace(result.HyperlinkTarget))
                                    Context.RefHyperlinks.Add(new DxpRefHyperlink(bookmark, result.HyperlinkTarget!, text));
                                if (!string.IsNullOrWhiteSpace(result.FootnoteText))
                                {
                                    var footnoteText = result.FootnoteText!;
                                    var footnoteMark = result.FootnoteMark ?? string.Empty;
                                    Context.RefFootnotes.Add(new DxpRefFootnote(bookmark, footnoteMark, footnoteText));
                                }
                                value = new DxpFieldValue(text);
                                return (true, value);
                            }
                        }

                        if (ast.FormatSpecs.Count > 0 &&
                            Context.TryGetBookmarkValue(bookmark, out var bookmarkValue))
                        {
                            value = bookmarkValue;
                            return (true, value);
                        }

                        if (Context.TryGetBookmarkNodes(bookmark, out var bmNodes))
                        {
                            string text = bmNodes.ToPlainText();
                            if (hasRefSwitches && switches.ContainsKey('t'))
                                text = StripNonNumeric(text);
                            value = new DxpFieldValue(text);
                            return (true, value);
                        }

                        var documentNodes = documentContext?.DocumentIndex.BookmarkNodes;
                        if (documentNodes != null && documentNodes.TryGetValue(bookmark, out var docNodes))
                        {
                            string text = docNodes.ToPlainText();
                            if (hasRefSwitches && switches.ContainsKey('t'))
                                text = StripNonNumeric(text);
                            value = new DxpFieldValue(text);
                            return (true, value);
                        }

                        _logger?.LogWarning("REF could not resolve bookmark '{Bookmark}'.", bookmark);
                        value = new DxpFieldValue(RefNotFoundError);
                        return (true, value);
                    }
                }
                else
                {
                    _logger?.LogWarning("REF field missing arguments.");
                }
                value = new DxpFieldValue(RefNotFoundError);
                return (true, value);
            case "TITLE":
            case "SUBJECT":
            case "AUTHOR":
            case "KEYWORDS":
            case "COMMENTS":
                {
                    var resolver = Context.ValueResolver ?? _resolver;
                    value = await resolver.ResolveAsync(fieldType,
                        DxpFieldValueKindHint.DocumentProperty, Context) ??
                        new DxpFieldValue(string.Empty);
                    return (true, value);
                }
            case "LASTSAVEDBY":
                {
                    var resolver = Context.ValueResolver ?? _resolver;
                    value = await resolver.ResolveAsync("LastSavedBy",
                        DxpFieldValueKindHint.DocumentProperty, Context) ??
                        new DxpFieldValue(string.Empty);
                    return (true, value);
                }
            case "DOCPROPERTY":
                if (ast.ArgumentsText != null)
                {
                    var tokens = TokenizeArgs(ast.ArgumentsText);
                    if (tokens.Count > 0)
                    {
                        var resolver = Context.ValueResolver ?? _resolver;
                        var name = await ExpandNestedTextAsync(tokens[0], documentContext);
                        var resolved = await resolver.ResolveAsync(name, DxpFieldValueKindHint.DocumentProperty, Context);
                        if (resolved == null)
                        {
                            value = new DxpFieldValue(DocPropertyUnknownError);
                            if (_logger?.IsEnabled(LogLevel.Debug) == true)
                                _logger.LogDebug("DOCPROPERTY '{Name}' not resolved; using error text.", name);
                        }
                        else
                        {
                            value = resolved.Value;
                        }
                        return (true, value);
                    }
                }
                _logger?.LogWarning("DOCPROPERTY field missing arguments.");
                value = new DxpFieldValue(DocPropertyUnknownError);
                return (true, value);
            case "MERGEFIELD":
                if (ast.ArgumentsText != null)
                {
                    var tokens = TokenizeArgs(ast.ArgumentsText);
                    if (tokens.Count > 0)
                    {
                        string name = tokens[0];
                        name = await ExpandNestedTextAsync(name, documentContext);
                        if (TryResolveMergeFieldName(name, ast, out var mapped))
                            name = mapped;
                        var cursor = Context.MergeCursor;
                        if (cursor?.HasCurrent == true)
                        {
                            var cursorValue = cursor.GetValue(name);
                            if (cursorValue != null)
                            {
                                value = cursorValue.Value;
                                return (true, value);
                            }
                        }
                        var resolver = Context.ValueResolver ?? _resolver;
                        var resolved = await resolver.ResolveAsync(name, DxpFieldValueKindHint.MergeField, Context);
                        value = resolved ?? (_options.UseMarginStoryMergeFieldPlaceholders &&
                            documentContext?.CurrentPart is HeaderPart or FooterPart
                            ? new DxpFieldValue($"«{name}»") : new DxpFieldValue(string.Empty));
                        if (resolved == null && _logger?.IsEnabled(LogLevel.Debug) == true)
                            _logger.LogDebug("MERGEFIELD '{Name}' not resolved; using fallback value.", name);
                        return (true, value);
                    }
                }
                _logger?.LogWarning("MERGEFIELD field missing arguments.");
                return (false, value);
            case "MERGEREC":
            {
                var cursor = Context.MergeCursor;
                if (cursor?.HasCurrent == true)
                {
                    value = new DxpFieldValue(cursor.RecordIndex);
                    return (true, value);
                }
                value = new DxpFieldValue(string.Empty);
                return (true, value);
            }
            case "MERGESEQ":
                if (Context.MergeSequence > 0)
                    value = new DxpFieldValue(Context.MergeSequence);
                else
                    value = new DxpFieldValue(string.Empty);
                return (true, value);
            case "GREETINGLINE":
            case "ADDRESSBLOCK":
            {
                var cursor = Context.MergeCursor;
                if (cursor?.HasCurrent == true)
                {
                    var culture = Context.Culture ?? CultureInfo.CurrentCulture;
                    var provider = ResolveMergeMacroProvider(Context, culture);
                    var resolved = provider.Resolve(fieldType, cursor, culture);
                    value = new DxpFieldValue(resolved ?? string.Empty);
                    return (true, value);
                }
                value = new DxpFieldValue(string.Empty);
                return (true, value);
            }
            case "NUMPAGES":
                if (string.IsNullOrWhiteSpace(documentContext?.ExtendedProperties?
                    .Pages?.Text))
                    return (false, value);
                value = ResolveDocumentMetricValue(documentContext, props => props.Pages, "NUMPAGES");
                return (true, value);
            case "NUMWORDS":
                if (string.IsNullOrWhiteSpace(documentContext?.ExtendedProperties?
                    .Words?.Text))
                    return (false, value);
                value = ResolveDocumentMetricValue(documentContext, props => props.Words, "NUMWORDS");
                return (true, value);
            case "NUMCHARS":
                if (string.IsNullOrWhiteSpace(documentContext?.ExtendedProperties?
                    .Characters?.Text))
                    return (false, value);
                value = ResolveDocumentMetricValue(documentContext, props => props.Characters, "NUMCHARS");
                return (true, value);
            case "NEXT":
                AdvanceMergeCursor(skipOutput: false);
                value = new DxpFieldValue(string.Empty);
                return (true, value);
            case "SEQ":
                if (ast.ArgumentsText != null)
                {
                    var tokens = TokenizeArgs(ast.ArgumentsText);
                    if (tokens.Count > 0)
                    {
                        string identifier = tokens[0];
                        string? bookmark = tokens.Count > 1 ? tokens[1] : null;
                        identifier = await ExpandNestedTextAsync(identifier, documentContext);
                        if (!string.IsNullOrEmpty(bookmark))
                        {
                            var expandedBookmark = await ExpandNestedTextAsync(bookmark!, documentContext);
                            bookmark = expandedBookmark;
                        }
                        var switches = ParseNonFormatSwitches(ast.RawText);
                        bool repeat = switches.ContainsKey('c');
                        bool hide = switches.ContainsKey('h');
                        bool hasStar = ast.RawText.IndexOf("\\*", StringComparison.Ordinal) >= 0;

                        int? reset = ParseIntSwitchValue(switches, 'r');
                        if (reset == null && switches.ContainsKey('r'))
                            _logger?.LogWarning("SEQ switch '\\r' is invalid; expected integer.");
                        if (reset.HasValue)
                            Context.SetSequence(identifier, reset.Value);

                        if (switches.TryGetValue('s', out var levelText) && !string.IsNullOrWhiteSpace(levelText) &&
                            !int.TryParse(levelText, out _))
                        {
                            _logger?.LogWarning("SEQ switch '\\s' is invalid; expected integer.");
                        }
                        ApplySequenceResetByHeading(identifier, switches);

                        bool bookmarkReset = false;
                        if (!string.IsNullOrWhiteSpace(bookmark))
                        {
                            var bookmarkName = bookmark!;
                            if (Context.TryGetBookmarkNodes(bookmarkName, out var bmNodes) &&
                            TryParseNumber(bmNodes.ToPlainText(), out var bmNumber))
                            {
                                Context.SetSequence(identifier, (int)Math.Floor(bmNumber));
                                bookmarkReset = true;
                            }
                        }

                        int seqValue;
                        if (repeat || reset.HasValue || bookmarkReset)
                            seqValue = Context.GetSequence(identifier);
                        else
                            seqValue = Context.NextSequence(identifier);

                        // Track most recent sequence value for numbereditem lookups.
                        Context.SetNumberedItem(identifier, seqValue.ToString(CultureInfo.InvariantCulture));

                        bool shouldHide = hide && !hasStar;
                        value = shouldHide ? new DxpFieldValue(string.Empty) : new DxpFieldValue(seqValue);
                        return (true, value);
                    }
                }
                _logger?.LogWarning("SEQ field missing arguments.");
                return (false, value);
            case "ASK":
                if (ast.ArgumentsText != null)
                {
                    var tokens = TokenizeArgs(ast.ArgumentsText);
                    if (tokens.Count > 0)
                    {
                        string bookmark = tokens[0];
                        var promptSpec = await CreatePromptFieldSpecAsync(
                            ast.RawText,
                            ast,
                            1,
                            cachedText: null,
                            documentContext);
                        var resolution = await ResolvePromptFieldAsync(
                            promptSpec,
                            allowCacheOnNull: false,
                            _delegates.AskAsync == null
                                ? null
                                : _ => _delegates.AskAsync(
                                    new DxpAskRequest(
                                        bookmark,
                                        ast.RawText,
                                        promptSpec.PromptText,
                                        promptSpec.DefaultText,
                                        promptSpec.AskOnce),
                                    Context));
                        string resolved = resolution?.Text ?? string.Empty;
                        if (resolution != null)
                            RememberPromptResponse(promptSpec, resolution);

                        Context.SetBookmarkNodes(bookmark, DxpFieldNodeBuffer.FromText(resolved));
                        Context.SetBookmarkValue(bookmark, new DxpFieldValue(resolved));
                        value = new DxpFieldValue(string.Empty);
                        return (true, value);
                    }
                }
                _logger?.LogWarning("ASK field missing arguments.");
                return (false, value);
            case "DATABASE":
                {
                    var execution = await ExecuteDatabaseAsync(
                        new DxpFieldInstruction(ast.RawText),
                        documentContext,
                        cancellationToken);
                    if (execution != null)
                    {
                        value = TryGetSingleDatabaseValue(execution.Value.Result, execution.Value.Request)
                            ?? new DxpFieldValue(RenderDatabaseResult(
                                execution.Value.Result,
                                execution.Value.Request));
                        return (true, value);
                    }
                }
                _logger?.LogWarning("DATABASE field missing SQL query (expected the Word \\s switch).");
                return (false, value);
            default:
                return (false, value);
        }
    }

    internal async Task<(DxpDatabaseRequest Request, DxpDatabaseResult? Result)?> ExecuteDatabaseAsync(
        DxpFieldInstruction instruction,
        DxpIDocumentContext? documentContext,
        CancellationToken cancellationToken = default)
    {
        var spec = DxpDatabaseFieldParser.Parse(instruction.InstructionText);
        if (string.IsNullOrWhiteSpace(spec.QueryText))
            return null;

        string query = await ExpandNestedTextAsync(spec.QueryText!, documentContext);
        string? dataSource = spec.DataSource == null
            ? null
            : await ExpandNestedTextAsync(spec.DataSource, documentContext);
        string? connectionInfo = spec.ConnectionInfo == null
            ? null
            : await ExpandNestedTextAsync(spec.ConnectionInfo, documentContext);

        Dictionary<string, DxpFieldValue>? parameters = null;
        if (spec.PositionalArguments.Count > 1)
        {
            var tokens = spec.PositionalArguments.ToList();
            parameters = await ParseDatabaseParametersAsync(tokens, documentContext);
        }

        var request = new DxpDatabaseRequest(
            query,
            parameters is { Count: > 0 } ? parameters : null,
            spec.Options,
            Context.Culture,
            dataSource,
            connectionInfo,
            spec.IncludeColumnHeadings,
            spec.FirstRecord,
            spec.LastRecord,
            spec.TableFormat,
            spec.TableFormatAttributes,
            spec.InsertAtMergeStart);

        if (Context.DatabaseProvider == null)
        {
            _logger?.LogInformation("DATABASE provider not configured; returning empty.");
            return (request, null);
        }

        var result = await Context.DatabaseProvider.ExecuteAsync(request, cancellationToken);
        return (request, result);
    }

    private async Task<DxpFieldEvalResult?> EvalIfAsync(DxpFieldAst ast, DxpIDocumentContext? documentContext)
    {
        if (ast.ArgumentsText == null)
            return null;
        if (!TryParseIfArgs(ast.ArgumentsText, out var left, out var op, out var right, out var trueText, out var falseText))
        {
            _logger?.LogWarning("IF field has invalid arguments.");
            return null;
        }

        string leftValue = await ResolveValueAsync(left, documentContext);
        string rightValue = await ResolveValueAsync(right, documentContext);
        bool condition = EvaluateComparison(leftValue, op, rightValue);
        _logger?.LogInformation("IF evaluated to {Condition}.", condition);
        string branch = condition ? trueText : (falseText ?? string.Empty);
        var value = await ResolveValueWithTypeAsync(branch, documentContext);
        string text = ast.FormatSpecs.Count > 0
            ? _formatter.Format(value, ast.FormatSpecs, Context)
            : await ResolveValueAsync(branch, documentContext);
        return new DxpFieldEvalResult(DxpFieldEvalStatus.Resolved, text, Value: value);
    }

    private async Task<DxpFieldEvalResult> EvalDocVariableAsync(
        DxpFieldInstruction instruction,
        DxpFieldAst ast,
        DxpIDocumentContext? documentContext)
    {
        var tokens = ast.ArgumentsText == null
            ? new List<string>()
            : TokenizeArgs(ast.ArgumentsText);
        if (tokens.Count == 0)
        {
            _logger?.LogWarning("DOCVARIABLE field missing arguments.");
            var error = new DxpFieldValue(DocVariableMissingError);
            return new DxpFieldEvalResult(
                DxpFieldEvalStatus.Resolved,
                _formatter.Format(error, ast.FormatSpecs, Context),
                Value: error);
        }

        string name = await ExpandNestedTextAsync(tokens[0], documentContext);
        if (_delegates.ResolveDocVariableNodesAsync != null)
        {
            DxpFieldNodeBuffer? nodes = await _delegates.ResolveDocVariableNodesAsync(name, Context);
            if (nodes != null)
            {
                Context.SetDocVariableNodes(name, nodes);
                var nodeValue = new DxpFieldValue(nodes.ToPlainText());
                return new DxpFieldEvalResult(
                    DxpFieldEvalStatus.Resolved,
                    _formatter.Format(nodeValue, ast.FormatSpecs, Context),
                    Value: nodeValue);
            }
        }

        var resolver = Context.ValueResolver ?? _resolver;
        DxpFieldValue? resolved = await resolver.ResolveAsync(
            name,
            DxpFieldValueKindHint.DocVariable,
            Context);
        if (resolved.HasValue)
        {
            Context.SetDocVariableNodes(
                name,
                DxpFieldNodeBuffer.FromText(ToDefaultString(resolved.Value)));
            return new DxpFieldEvalResult(
                DxpFieldEvalStatus.Resolved,
                _formatter.Format(resolved.Value, ast.FormatSpecs, Context),
                Value: resolved.Value);
        }

        switch (_options.MissingDocVariableBehavior)
        {
            case DxpMissingDocVariableBehavior.UseCache when instruction.CachedResult != null:
                _logger?.LogInformation(
                    "DOCVARIABLE '{Name}' not resolved; using cached result.",
                    name);
                return new DxpFieldEvalResult(
                    DxpFieldEvalStatus.UsedCache,
                    instruction.CachedResult);
            case DxpMissingDocVariableBehavior.UseCache:
            case DxpMissingDocVariableBehavior.Skip:
                _logger?.LogInformation(
                    "DOCVARIABLE '{Name}' not resolved; skipping.",
                    name);
                return new DxpFieldEvalResult(DxpFieldEvalStatus.Skipped, null);
            default:
                var error = new DxpFieldValue(DocVariableMissingError);
                Context.SetDocVariableNodes(name, DxpFieldNodeBuffer.FromText(DocVariableMissingError));
                if (_logger?.IsEnabled(LogLevel.Debug) == true)
                    _logger.LogDebug("DOCVARIABLE '{Name}' not resolved; using error text.", name);
                return new DxpFieldEvalResult(
                    DxpFieldEvalStatus.Resolved,
                    _formatter.Format(error, ast.FormatSpecs, Context),
                    Value: error);
        }
    }

    internal readonly record struct DxpIfConditionResult(bool Success, bool Condition, string? TrueText, string? FalseText);

    internal Task<DxpFieldValue> ResolveSemanticValueAsync(
        string token,
        DxpIDocumentContext? documentContext = null)
        => ResolveValueWithTypeAsync(token, documentContext);

    internal bool EvaluateSemanticComparison(DxpFieldValue left, string op, DxpFieldValue right)
        => EvaluateComparison(ToDefaultString(left), op, ToDefaultString(right));

    internal async Task<DxpIfConditionResult?> EvaluateIfConditionAsync(
        string instructionText,
        DxpIDocumentContext? documentContext = null)
    {
        var parse = _parser.Parse(instructionText);
        if (!parse.Success || parse.Ast.FieldType == null)
            return null;
        if (!parse.Ast.FieldType.Equals("IF", StringComparison.OrdinalIgnoreCase))
            return null;
        if (parse.Ast.ArgumentsText == null)
            return null;
        if (!TryParseIfArgs(parse.Ast.ArgumentsText, out var left, out var op, out var right, out var trueText, out var falseText))
            return new DxpIfConditionResult(false, false, null, null);

        string leftValue = await ResolveValueAsync(left, documentContext);
        string rightValue = await ResolveValueAsync(right, documentContext);
        bool condition = EvaluateComparison(leftValue, op, rightValue);
        _logger?.LogInformation("IF evaluated to {Condition}.", condition);
        return new DxpIfConditionResult(true, condition, trueText, falseText);
    }

    private async Task<DxpFieldEvalResult?> EvalCompareAsync(DxpFieldAst ast, DxpIDocumentContext? documentContext)
    {
        if (ast.ArgumentsText == null)
            return null;
        if (!TryParseCompareArgs(ast.ArgumentsText, out var left, out var op, out var right))
        {
            _logger?.LogWarning("COMPARE field has invalid arguments.");
            return null;
        }

        string leftValue = await ResolveValueAsync(left, documentContext);
        string rightValue = await ResolveValueAsync(right, documentContext);
        bool condition = EvaluateComparison(leftValue, op, rightValue);
        _logger?.LogInformation("COMPARE evaluated to {Condition}.", condition);
        var value = new DxpFieldValue(condition ? 1.0 : 0.0);
        string text = _formatter.Format(value, ast.FormatSpecs, Context);
        return new DxpFieldEvalResult(DxpFieldEvalStatus.Resolved, text, Value: value);
    }

    private async Task<DxpFieldEvalResult?> EvalSkipIfAsync(
        DxpFieldAst ast,
        bool skipOutput,
        DxpIDocumentContext? documentContext)
    {
        if (ast.ArgumentsText == null)
            return null;
        if (!TryParseCompareArgs(ast.ArgumentsText, out var left, out var op, out var right))
        {
            _logger?.LogWarning("SKIPIF/NEXTIF field has invalid arguments.");
            return null;
        }

        string leftValue = await ResolveValueAsync(left, documentContext);
        string rightValue = await ResolveValueAsync(right, documentContext);
        bool condition = EvaluateComparison(leftValue, op, rightValue);
        _logger?.LogInformation("SKIPIF evaluated to {Condition}.", condition);
        if (condition)
        {
            AdvanceMergeCursor(skipOutput);
            return new DxpFieldEvalResult(DxpFieldEvalStatus.Skipped, null);
        }
        return new DxpFieldEvalResult(DxpFieldEvalStatus.Resolved, string.Empty);
    }

    private async Task<DxpFieldEvalResult> EvalFillInAsync(
        DxpFieldInstruction instruction,
        DxpFieldAst ast,
        DxpIDocumentContext? documentContext)
    {
        var promptSpec = await CreatePromptFieldSpecAsync(
            instruction.InstructionText,
            ast,
            0,
            instruction.CachedResult,
            documentContext);

        try
        {
            var resolution = await ResolvePromptFieldAsync(
                promptSpec,
                allowCacheOnNull: _options.UseCacheOnNull,
                _delegates.FillInAsync == null
                    ? null
                    : _ => _delegates.FillInAsync(
                        new DxpFillInRequest(
                            instruction.InstructionText,
                            promptSpec.PromptText,
                            promptSpec.CachedText,
                            promptSpec.DefaultText,
                            promptSpec.AskOnce,
                            promptSpec.PriorResponseText),
                        Context));
            if (resolution == null)
                return new DxpFieldEvalResult(DxpFieldEvalStatus.Skipped, null);

            RememberPromptResponse(promptSpec, resolution);

            if (resolution.Status == DxpFieldEvalStatus.UsedCache)
                return new DxpFieldEvalResult(DxpFieldEvalStatus.UsedCache, resolution.Text);

            string text = _formatter.Format(new DxpFieldValue(resolution.Text), ast.FormatSpecs, Context);
            _logger?.LogInformation("Resolved field '{FieldType}'.", "FILLIN");
            return new DxpFieldEvalResult(DxpFieldEvalStatus.Resolved, text);
        }
        catch when (_options.UseCacheOnError && HasUsablePromptCache(promptSpec.CachedText))
        {
            _logger?.LogInformation(
                "Using cached result for FILLIN instruction '{Instruction}' after callback error.",
                instruction.InstructionText);
            return new DxpFieldEvalResult(DxpFieldEvalStatus.UsedCache, promptSpec.CachedText);
        }
    }

    private async Task<DxpPromptFieldSpec> CreatePromptFieldSpecAsync(
        string instructionText,
        DxpFieldAst ast,
        int promptTokenIndex,
        string? cachedText,
        DxpIDocumentContext? documentContext)
    {
        var tokens = string.IsNullOrWhiteSpace(ast.ArgumentsText)
            ? new List<string>()
            : TokenizeArgs(ast.ArgumentsText);
        string? promptText = tokens.Count > promptTokenIndex
            ? await ResolveValueAsync(tokens[promptTokenIndex], documentContext)
            : null;

        var switches = ParseNonFormatSwitches(ast.RawText);
        bool hasDefault = switches.TryGetValue('d', out var defaultText);
        if (hasDefault)
            defaultText = await ResolveValueAsync(defaultText ?? string.Empty, documentContext);

        bool hasPriorResponse = Context.TryGetLastPromptResponse(out var priorResponseText);
        return new DxpPromptFieldSpec(
            NormalizePromptFieldKey(instructionText),
            promptText,
            defaultText,
            hasDefault,
            switches.ContainsKey('o'),
            cachedText,
            priorResponseText,
            hasPriorResponse);
    }

    private async Task<DxpPromptResolution?> ResolvePromptFieldAsync(
        DxpPromptFieldSpec spec,
        bool allowCacheOnNull,
        Func<string?, Task<DxpFieldValue?>>? callback)
    {
        if (spec.AskOnce && Context.TryGetPromptOnceResponse(spec.MemoryKey, out var onceText))
            return new DxpPromptResolution(onceText ?? string.Empty, DxpFieldEvalStatus.Resolved, false, false);

        if (callback != null)
        {
            var response = await callback(spec.PromptText);
            if (response != null)
                return new DxpPromptResolution(ToDefaultString(response.Value), DxpFieldEvalStatus.Resolved, spec.AskOnce, true);
        }

        if (allowCacheOnNull && HasUsablePromptCache(spec.CachedText))
            return new DxpPromptResolution(spec.CachedText!, DxpFieldEvalStatus.UsedCache, spec.AskOnce, false);

        if (spec.HasDefault)
            return new DxpPromptResolution(spec.DefaultText ?? string.Empty, DxpFieldEvalStatus.Resolved, spec.AskOnce, false);

        if (spec.HasPriorResponse)
            return new DxpPromptResolution(spec.PriorResponseText ?? string.Empty, DxpFieldEvalStatus.Resolved, spec.AskOnce, false);

        return null;
    }

    private void RememberPromptResponse(DxpPromptFieldSpec spec, DxpPromptResolution resolution)
    {
        if (resolution.RememberAsPriorResponse)
            Context.SetLastPromptResponse(resolution.Text);
        if (resolution.RememberForAskOnce)
            Context.RememberPromptOnceResponse(spec.MemoryKey, resolution.Text);
    }

    private static bool HasUsablePromptCache(string? cachedText)
        => !string.IsNullOrWhiteSpace(cachedText);

    private static string NormalizePromptFieldKey(string instructionText)
        => instructionText.Trim();

    private void AdvanceMergeCursor(bool skipOutput)
    {
        var cursor = Context.MergeCursor;
        if (cursor == null)
            return;

        Context.RegisterMergeRecordAction(
            skipOutput ? DxpMergeRecordAction.SkipOutput : DxpMergeRecordAction.Advance);
        cursor.MoveNext();
    }

    private static DxpIMergeMacroProvider ResolveMergeMacroProvider(DxpFieldEvalContext context, CultureInfo culture)
    {
        if (context.MergeMacroProvider != null)
            return context.MergeMacroProvider;
        return context.MergeMacroRegistry.Resolve(culture);
    }

    private string ToDefaultString(DxpFieldValue value)
    {
        switch (value.Kind)
        {
            case DxpFieldValueKind.String:
                return value.StringValue ?? string.Empty;
            case DxpFieldValueKind.Number:
            {
                if (!value.NumberValue.HasValue)
                    return string.Empty;
                var culture = Context.Culture ?? CultureInfo.CurrentCulture;
                return value.NumberValue.Value.ToString(culture);
            }
            case DxpFieldValueKind.DateTime:
            {
                if (!value.DateTimeValue.HasValue)
                    return string.Empty;
                var culture = Context.Culture ?? CultureInfo.CurrentCulture;
                return value.DateTimeValue.Value.ToString(culture);
            }
            default:
                return string.Empty;
        }
    }

    private bool TryParseIfArgs(
        string argsText,
        out string left,
        out string op,
        out string right,
        out string trueText,
        out string? falseText)
    {
        left = op = right = trueText = string.Empty;
        falseText = null;
        var tokens = TokenizeArgs(argsText, splitAdjacentQuotes: true);
        NormalizeCompactComparison(tokens);
        if (tokens.Count < 4)
            return false;

        left = tokens[0];
        op = tokens[1];
        right = tokens[2];
        trueText = tokens[3];
        if (tokens.Count > 4)
            falseText = tokens[4];
        return true;
    }

    private bool TryParseCompareArgs(string argsText, out string left, out string op, out string right)
    {
        left = op = right = string.Empty;
        var tokens = TokenizeArgs(argsText);
        NormalizeCompactComparison(tokens);
        if (tokens.Count < 3)
            return false;
        left = tokens[0];
        op = tokens[1];
        right = tokens[2];
        return true;
    }

    private static void NormalizeCompactComparison(List<string> tokens)
    {
        if (tokens.Count < 2)
            return;

        string compact = tokens[1];
        string? op = compact.StartsWith("<>", StringComparison.Ordinal) ||
            compact.StartsWith(">=", StringComparison.Ordinal) ||
            compact.StartsWith("<=", StringComparison.Ordinal)
                ? compact.Substring(0, 2)
                : compact.Length > 0 && compact[0] is '=' or '>' or '<'
                    ? compact.Substring(0, 1)
                    : null;
        if (op == null || compact.Length == op.Length)
            return;

        tokens[1] = op;
        tokens.Insert(2, compact.Substring(op.Length));
    }

    private List<string> TokenizeArgs(string text, bool splitAdjacentQuotes = false)
    {
        var tokens = new List<string>();
        bool inQuote = false;
        bool justClosedQuote = false;
        var current = new System.Text.StringBuilder();
        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch == '"')
            {
                if (inQuote && i > 0 && text[i - 1] == '\\')
                {
                    if (current.Length > 0)
                        current.Length -= 1; // remove escape backslash
                    current.Append('"');
                    continue;
                }
                // An opening quote immediately after a closing quote starts a new IF argument.
                if (splitAdjacentQuotes && justClosedQuote)
                {
                    tokens.Add(current.ToString());
                    current.Clear();
                }
                inQuote = !inQuote;
                justClosedQuote = !inQuote;
                continue;
            }

            if (!inQuote && ch == '{')
            {
                int start = i;
                int depth = 0;
                for (; i < text.Length; i++)
                {
                    if (text[i] == '{')
                        depth++;
                    else if (text[i] == '}')
                    {
                        depth--;
                        if (depth == 0)
                        {
                            i++;
                            break;
                        }
                    }
                }
                string token = text.Substring(start, i - start).Trim();
                if (current.Length > 0)
                {
                    tokens.Add(current.ToString());
                    current.Clear();
                }
                if (token.Length > 0)
                    tokens.Add(token);
                justClosedQuote = false;
                i--;
                continue;
            }

            if (!inQuote && char.IsWhiteSpace(ch))
            {
                if (current.Length > 0)
                {
                    tokens.Add(current.ToString());
                    current.Clear();
                    justClosedQuote = false;
                }
                else if (justClosedQuote)
                {
                    tokens.Add(string.Empty);
                    justClosedQuote = false;
                }
                continue;
            }

            current.Append(ch);
            justClosedQuote = false;
        }

        if (current.Length > 0)
            tokens.Add(current.ToString());
        else if (justClosedQuote)
            tokens.Add(string.Empty);
        return tokens;
    }

    private bool EvaluateComparison(string leftValue, string op, string rightValue)
    {
        bool leftNumeric = TryParseNumber(leftValue, out var leftNum);
        bool rightNumeric = TryParseNumber(rightValue, out var rightNum);
        bool knownOp = op is "=" or "<>" or ">" or "<" or ">=" or "<=";

        bool isNumeric = leftNumeric && rightNumeric;
        if ((op == "=" || op == "<>") && ContainsWildcards(rightValue))
        {
            bool match = WildcardMatch(leftValue, rightValue);
            return op == "=" ? match : !match;
        }

        if (isNumeric)
        {
            if (!knownOp)
                _logger?.LogWarning("Unsupported comparison operator '{Operator}'.", op);
            return op switch {
                "=" => leftNum == rightNum,
                "<>" => leftNum != rightNum,
                ">" => leftNum > rightNum,
                "<" => leftNum < rightNum,
                ">=" => leftNum >= rightNum,
                "<=" => leftNum <= rightNum,
                _ => false
            };
        }

        int cmp = string.Compare(leftValue, rightValue, StringComparison.Ordinal);
        if (!knownOp)
            _logger?.LogWarning("Unsupported comparison operator '{Operator}'.", op);
        return op switch {
            "=" => cmp == 0,
            "<>" => cmp != 0,
            ">" => cmp > 0,
            "<" => cmp < 0,
            ">=" => cmp >= 0,
            "<=" => cmp <= 0,
            _ => false
        };
    }

    private async Task<string> ResolveValueAsync(string token, DxpIDocumentContext? documentContext)
    {
        string unquoted = token;
        if (token.Length >= 2 && token[0] == '"' && token[token.Length - 1] == '"')
            unquoted = token.Substring(1, token.Length - 2);

        if (TryGetSingleNestedInstruction(unquoted, out string nestedInstruction))
        {
            DxpFieldEvalResult nested = await EvalAsync(
                new DxpFieldInstruction(nestedInstruction), documentContext);
            return nested.Text ?? string.Empty;
        }

        string expanded = await ExpandNestedFieldsAsync(unquoted, documentContext);
        var resolver = Context.ValueResolver ?? _resolver;
        DxpFieldValue? resolvedValue = await resolver.ResolveAsync(expanded, DxpFieldValueKindHint.Any, Context);
        return resolvedValue.HasValue ? ToDefaultString(resolvedValue.Value) : expanded;
    }

    private async Task<DxpFieldValue> ResolveValueWithTypeAsync(
        string token,
        DxpIDocumentContext? documentContext)
    {
        string unquoted = token;
        if (token.Length >= 2 && token[0] == '"' && token[token.Length - 1] == '"')
            unquoted = token.Substring(1, token.Length - 2);

        if (TryGetSingleNestedInstruction(unquoted, out string nestedInstruction))
        {
            DxpFieldEvalResult nested = await EvalAsync(
                new DxpFieldInstruction(nestedInstruction), documentContext);
            if (nested.Value.HasValue)
                return nested.Value.Value;
            return new DxpFieldValue(nested.Text ?? string.Empty);
        }

        string expanded = await ExpandNestedFieldsAsync(unquoted, documentContext);

        var resolver = Context.ValueResolver ?? _resolver;
        DxpFieldValue? resolvedValue = await resolver.ResolveAsync(expanded, DxpFieldValueKindHint.Any, Context);
        if (resolvedValue.HasValue)
            return resolvedValue.Value;

        if (_logger?.IsEnabled(LogLevel.Debug) == true)
            _logger.LogDebug("Value resolver miss for '{Token}'.", expanded);
        return new DxpFieldValue(expanded);
    }

    private static bool TryGetSingleNestedInstruction(string text, out string instruction)
    {
        string trimmed = text.Trim();
        instruction = string.Empty;
        if (trimmed.Length < 2 || trimmed[0] != '{')
            return false;

        int depth = 0;
        bool inQuote = false;
        for (int index = 0; index < trimmed.Length; index++)
        {
            char ch = trimmed[index];
            if (ch == '"' && (index == 0 || trimmed[index - 1] != '\\'))
                inQuote = !inQuote;
            if (inQuote)
                continue;
            if (ch == '{')
                depth++;
            else if (ch == '}' && --depth == 0)
            {
                if (index != trimmed.Length - 1)
                    return false;
                instruction = trimmed.Substring(1, trimmed.Length - 2).Trim();
                return instruction.Length > 0;
            }
            if (depth < 0)
                return false;
        }
        return false;
    }

    private async Task<string> ExpandNestedTextAsync(string token, DxpIDocumentContext? documentContext)
    {
        string unquoted = token;
        if (token.Length >= 2 && token[0] == '"' && token[token.Length - 1] == '"')
            unquoted = token.Substring(1, token.Length - 2);
        return await ExpandNestedFieldsAsync(unquoted, documentContext);
    }

    private async Task<string> ExpandNestedFieldsAsync(string text, DxpIDocumentContext? documentContext)
    {
        int start = text.IndexOf('{');
        if (start < 0)
            return text;

        var sb = new System.Text.StringBuilder();
        int i = 0;
        while (i < text.Length)
        {
            if (text[i] != '{')
            {
                sb.Append(text[i]);
                i++;
                continue;
            }

            int depth = 0;
            int begin = i;
            for (; i < text.Length; i++)
            {
                if (text[i] == '{')
                    depth++;
                else if (text[i] == '}')
                {
                    depth--;
                    if (depth == 0)
                    {
                        i++;
                        break;
                    }
                }
            }

            if (depth != 0)
            {
                _logger?.LogWarning("Unbalanced braces in nested field text; using literal remainder.");
                sb.Append(text.Substring(begin));
                break;
            }

            string inner = text.Substring(begin + 1, i - begin - 2).Trim();
            var nested = await EvalAsync(new DxpFieldInstruction(inner), documentContext);
            sb.Append(nested.Text ?? string.Empty);
        }

        return sb.ToString();
    }

    private bool TryParseNumber(string text, out double number)
    {
        var culture = Context.Culture ?? CultureInfo.CurrentCulture;
        if (double.TryParse(text, NumberStyles.Any, culture, out number))
            return true;
        if (Context.AllowInvariantNumericFallback &&
            double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out number))
            return true;
        number = 0;
        return false;
    }

    private async Task<double> EvalNestedFieldAsync(string instruction, DxpIDocumentContext? documentContext)
    {
        var nested = await EvalAsync(new DxpFieldInstruction(instruction), documentContext);
        if (nested.Text == null)
            return 0;
        if (TryParseNumber(nested.Text, out var num))
            return num;
        return 0;
    }

    private async Task<DxpFieldValue?> ResolveIdentifierValueAsync(string name)
    {
        var resolver = Context.ValueResolver ?? _resolver;
        return await resolver.ResolveAsync(name, DxpFieldValueKindHint.Any, Context);
    }

    private string FormatMergeField(DxpFieldValue value, DxpFieldAst ast)
    {
        string formatted = _formatter.Format(value, ast.FormatSpecs, Context);
        if (string.IsNullOrEmpty(formatted))
            return string.Empty;

        var switches = ParseNonFormatSwitches(ast.RawText);
        if (switches.TryGetValue('v', out var vertical) && vertical == null)
            formatted = string.Join("\n", formatted.ToCharArray());

        switches.TryGetValue('b', out var before);
        switches.TryGetValue('f', out var after);
        return string.Concat(before ?? string.Empty, formatted, after ?? string.Empty);
    }

    private bool TryResolveMergeFieldName(string name, DxpFieldAst ast, out string resolved)
    {
        resolved = name;
        var switches = ParseNonFormatSwitches(ast.RawText);
        if (!switches.ContainsKey('m'))
            return false;
        if (Context.TryGetMergeFieldAlias(name, out var alias) && !string.IsNullOrWhiteSpace(alias))
        {
            resolved = alias!;
            return true;
        }
        return false;
    }

    private Dictionary<char, string?> ParseNonFormatSwitches(string rawText)
    {
        var switches = new Dictionary<char, string?>();
        bool inQuote = false;
        int braceDepth = 0;
        var switchStarts = new List<int>();
        for (int i = 0; i < rawText.Length; i++)
        {
            char ch = rawText[i];
            if (inQuote && ch == '\\' && i + 1 < rawText.Length && rawText[i + 1] == '"')
            {
                i++;
                continue;
            }
            if (ch == '"')
            {
                inQuote = !inQuote;
                continue;
            }
            if (!inQuote)
            {
                if (ch == '{')
                {
                    braceDepth++;
                    continue;
                }
                if (ch == '}' && braceDepth > 0)
                {
                    braceDepth--;
                    continue;
                }
            }
            if (!inQuote && braceDepth == 0 && ch == '\\')
                switchStarts.Add(i);
        }

        for (int i = 0; i < switchStarts.Count; i++)
        {
            int start = switchStarts[i];
            int end = i + 1 < switchStarts.Count ? switchStarts[i + 1] : rawText.Length;
            string seg = rawText.Substring(start, end - start).Trim();
            int index = 0;
            while (index < seg.Length && seg[index] == '\\')
                index++;
            while (index < seg.Length && char.IsWhiteSpace(seg[index]))
                index++;
            if (index >= seg.Length)
                continue;
            char kind = seg[index];
            if (kind is '*' or '#' or '@')
                continue;
            string? arg = index + 1 < seg.Length ? seg.Substring(index + 1).Trim() : null;
            string? unquoted = UnquoteSwitchArg(arg);
            switches[kind] = unquoted;
        }

        return switches;
    }

    private static string? UnquoteSwitchArg(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
            return value;
        string trimmed = value!.Trim();
        if (trimmed.Length >= 2 && trimmed[0] == '"' && trimmed[trimmed.Length - 1] == '"')
            return trimmed.Substring(1, trimmed.Length - 2);
        return trimmed;
    }

    private static bool HasRefSwitches(Dictionary<char, string?> switches)
    {
        foreach (var key in switches.Keys)
        {
            switch (key)
            {
                case 'd':
                case 'f':
                case 'h':
                case 'n':
                case 'p':
                case 'r':
                case 't':
                case 'w':
                    return true;
            }
        }
        return false;
    }

    private async Task<Dictionary<string, DxpFieldValue>> ParseDatabaseParametersAsync(
        List<string> tokens,
        DxpIDocumentContext? documentContext)
    {
        var parameters = new Dictionary<string, DxpFieldValue>(StringComparer.OrdinalIgnoreCase);
        if (tokens.Count < 2)
            return parameters;

        for (int i = 1; i < tokens.Count; i += 2)
        {
            string nameToken = tokens[i];
            string name = await ExpandNestedTextAsync(nameToken, documentContext);
            if (string.IsNullOrWhiteSpace(name))
                continue;

            string valueToken = i + 1 < tokens.Count ? tokens[i + 1] : string.Empty;
            if (i + 1 >= tokens.Count)
                _logger?.LogWarning("DATABASE parameter '{Name}' missing value; using empty string.", name);
            string resolved = await ResolveValueAsync(valueToken, documentContext);
            parameters[name] = new DxpFieldValue(resolved);
        }

        return parameters;
    }

    private string RenderDatabaseResult(DxpDatabaseResult? result, DxpDatabaseRequest request)
    {
        if (result == null || result.Rows.Count == 0)
            return string.Empty;

        var sb = new System.Text.StringBuilder();
        int columnCount = result.Columns.Count;
        if (request.IncludeColumnHeadings && columnCount > 0)
        {
            var header = new string[columnCount];
            for (int i = 0; i < columnCount; i++)
                header[i] = result.Columns[i].Name ?? string.Empty;
            AppendDatabaseLine(sb, header);
        }

        foreach (var row in SelectDatabaseRows(result.Rows, request))
        {
            int cellCount = columnCount > 0 ? columnCount : row.Count;
            var cells = new string[cellCount];
            for (int i = 0; i < cellCount; i++)
            {
                DxpFieldValue? cell = i < row.Count ? row[i] : null;
                cells[i] = FormatDatabaseCell(cell);
            }
            AppendDatabaseLine(sb, cells);
        }

        return sb.ToString();
    }

    private static DxpFieldValue? TryGetSingleDatabaseValue(
        DxpDatabaseResult? result,
        DxpDatabaseRequest request)
    {
        if (result == null || request.IncludeColumnHeadings)
            return null;
        IReadOnlyList<IReadOnlyList<DxpFieldValue?>> rows =
            SelectDatabaseRows(result.Rows, request).ToList();
        if (rows.Count != 1 || rows[0].Count != 1 || !rows[0][0].HasValue)
            return null;
        return rows[0][0]!.Value;
    }

    internal string FormatDatabaseCellValue(DxpFieldValue? value) => FormatDatabaseCell(value);

    internal static IEnumerable<IReadOnlyList<DxpFieldValue?>> SelectDatabaseRows(
        IReadOnlyList<IReadOnlyList<DxpFieldValue?>> rows,
        DxpDatabaseRequest request)
    {
        int first = Math.Max(1, request.FirstRecord ?? 1);
        int last = Math.Min(rows.Count, request.LastRecord ?? rows.Count);
        if (last < first)
            return Enumerable.Empty<IReadOnlyList<DxpFieldValue?>>();
        return rows.Skip(first - 1).Take(last - first + 1);
    }

    private static void AppendDatabaseLine(System.Text.StringBuilder sb, IReadOnlyList<string> cells)
    {
        if (sb.Length > 0)
            sb.Append('\n');
        sb.Append(string.Join("\t", cells));
    }

    private string FormatDatabaseCell(DxpFieldValue? value)
    {
        if (!value.HasValue)
            return string.Empty;
        return ToDefaultString(value.Value);
    }

    private static string StripNonNumeric(string text)
    {
        if (string.IsNullOrEmpty(text))
            return text;
        var sb = new System.Text.StringBuilder(text.Length);
        foreach (char ch in text)
        {
            if (char.IsDigit(ch) || ch == '.' || ch == ',' || ch == '-' || ch == '–' || ch == '−')
                sb.Append(ch);
        }
        return sb.ToString();
    }

    private static int? ParseIntSwitchValue(Dictionary<char, string?> switches, char key)
    {
        if (!switches.TryGetValue(key, out var value) || string.IsNullOrWhiteSpace(value))
            return null;
        if (int.TryParse(value, out var parsed))
            return parsed;
        return null;
    }

    private void ApplySequenceResetByHeading(string identifier, Dictionary<char, string?> switches)
    {
        if (!switches.TryGetValue('s', out var value) || string.IsNullOrWhiteSpace(value))
            return;
        if (!int.TryParse(value, out var level))
            return;

        var current = Context.CurrentOutlineLevelProvider?.Invoke() ?? 0;
        if (current <= 0)
            return;

        string key = $"SEQ:{identifier}:LEVEL:{level}";
        if (!Context.TryGetSequenceResetKey(key, out var lastLevel) || lastLevel != current)
        {
            Context.SetSequence(identifier, 0);
            Context.SetSequenceResetKey(key, current);
        }
    }

    private char ResolveListSeparator()
    {
        var listSeparator = Context.ListSeparator;
        if (!string.IsNullOrEmpty(listSeparator))
            return listSeparator![0];

        var culture = Context.Culture ?? CultureInfo.CurrentCulture;
        string separator = culture.TextInfo.ListSeparator;
        return string.IsNullOrEmpty(separator) ? ',' : separator[0];
    }

    private static bool ContainsWildcards(string text) => text.IndexOfAny(new[] { '*', '?' }) >= 0;

    private static bool WildcardMatch(string input, string pattern)
    {
        int i = 0, p = 0, star = -1, match = 0;
        while (i < input.Length)
        {
            if (p < pattern.Length && (pattern[p] == '?' || pattern[p] == input[i]))
            {
                i++;
                p++;
            }
            else if (p < pattern.Length && pattern[p] == '*')
            {
                star = p++;
                match = i;
            }
            else if (star != -1)
            {
                p = star + 1;
                i = ++match;
            }
            else
            {
                return false;
            }
        }
        while (p < pattern.Length && pattern[p] == '*')
            p++;
        return p == pattern.Length;
    }

    private DxpFieldEvalResult FallbackToCacheOrSkip(DxpFieldInstruction instruction)
    {
        if (_options.UseCacheOnNull && instruction.CachedResult != null)
        {
            _logger?.LogInformation("Using cached result for instruction '{Instruction}'.", instruction.InstructionText);
            return new DxpFieldEvalResult(DxpFieldEvalStatus.UsedCache, instruction.CachedResult);
        }
        _logger?.LogInformation("Skipping field instruction '{Instruction}'.", instruction.InstructionText);
        return new DxpFieldEvalResult(DxpFieldEvalStatus.Skipped, null);
    }

    private static bool IsKnownFieldType(string fieldType)
    {
        return fieldType.Equals("IF", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("COMPARE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("SKIPIF", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("NEXTIF", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("NEXT", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("=", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("DATE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("TIME", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("CREATEDATE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("SAVEDATE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("PRINTDATE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("SET", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("REF", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("DOCVARIABLE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("DOCPROPERTY", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("LASTSAVEDBY", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("AUTHOR", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("TITLE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("SUBJECT", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("KEYWORDS", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("COMMENTS", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("MERGEFIELD", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("MERGEREC", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("MERGESEQ", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("AUTONUM", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("AUTONUMLGL", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("AUTONUMOUT", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("GREETINGLINE", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("ADDRESSBLOCK", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("NUMPAGES", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("NUMWORDS", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("NUMCHARS", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("SEQ", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("ASK", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("FILLIN", StringComparison.OrdinalIgnoreCase)
            || fieldType.Equals("DATABASE", StringComparison.OrdinalIgnoreCase);
    }

    private DxpFieldValue ResolveDocumentMetricValue(
        DxpIDocumentContext? documentContext,
        Func<DocumentFormat.OpenXml.ExtendedProperties.Properties, DocumentFormat.OpenXml.OpenXmlLeafTextElement?> selector,
        string fieldType)
    {
        if (documentContext?.ExtendedProperties == null)
        {
            _logger?.LogWarning("{FieldType} field missing extended document properties; returning empty.", fieldType);
            return new DxpFieldValue(string.Empty);
        }

        var element = selector(documentContext.ExtendedProperties);
        var text = element?.Text;
        if (string.IsNullOrWhiteSpace(text))
            return new DxpFieldValue(string.Empty);

        if (int.TryParse(text, out var number) && number == 0)
            return new DxpFieldValue(string.Empty);

        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var numeric))
            return new DxpFieldValue(numeric);

        return new DxpFieldValue(text!);
    }
}

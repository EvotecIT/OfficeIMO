namespace OfficeIMO.Publisher.Internal;

internal sealed class PublisherParseContext {
    private readonly List<OfficeDiagnostic> _diagnostics = new();
    private readonly HashSet<string> _diagnosticKeys = new(StringComparer.Ordinal);
    internal PublisherParseContext(PublisherLoadOptions options, CancellationToken token) { Options = options; Token = token; }
    internal PublisherLoadOptions Options { get; }
    internal CancellationToken Token { get; }
    internal int Records { get; private set; }
    internal long ImageBytes { get; private set; }
    private long _projectedElements, _projectedCharacters, _projectedGradientStops, _projectedPathCommands;
    private long _pathWorkItems;
    private long _imageProcessingBytes;
    private long _imageProcessingPixels;
    private long _textLayoutCharacters;
    private int _imageStoreEntries;
    internal int ImageStoreEntryCount => _imageStoreEntries;
    private long _tableModelItems, _tableModelCharacters;
    private long _parsedGradientStops;
    internal IReadOnlyList<OfficeDiagnostic> Diagnostics => _diagnostics;
    // Called on the decode-only context. Each projection starts with the same
    // source evidence and budgets, never with an earlier projection's work.
    internal PublisherParseContext ForProjection(CancellationToken token, long additionalImageBytes = 0, int additionalImageEntries = 0) {
        if (additionalImageBytes > Options.MaxTotalImageBytes - ImageBytes)
            throw Limit(nameof(PublisherLoadOptions.MaxTotalImageBytes), Options.MaxTotalImageBytes, "Publisher total image byte limit exceeded.");
        if (additionalImageEntries > Options.Limits.MaxItems - _imageStoreEntries)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher image store entry limit exceeded.");
        var result = new PublisherParseContext(Options, token) {
            Records = Records, ImageBytes = ImageBytes + additionalImageBytes,
            _imageStoreEntries = _imageStoreEntries + additionalImageEntries, _imageProcessingBytes = _imageProcessingBytes,
            _imageProcessingPixels = _imageProcessingPixels, _pathWorkItems = _pathWorkItems
        };
        foreach (OfficeDiagnostic diagnostic in _diagnostics)
            result.Add(diagnostic.Code, diagnostic.Message, diagnostic.LossKind, diagnostic.Location);
        return result;
    }
    internal static OfficeLimitExceededException Limit(string limitName, long limit, string message) =>
        new(OfficeLimitOwners.Publisher, limitName, limit, message: message);
    internal void Record() {
        Token.ThrowIfCancellationRequested();
        if (Records >= Options.Limits.MaxRecords) throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxRecords), Options.Limits.MaxRecords, "Publisher native record limit exceeded.");
        Records++;
    }
    internal void CheckDepth(int depth) {
        Token.ThrowIfCancellationRequested();
        if (depth > Options.MaxNestingDepth) throw Limit(nameof(PublisherLoadOptions.MaxNestingDepth), Options.MaxNestingDepth, "Publisher nesting limit exceeded.");
    }
    internal void AccountImage(int bytes) {
        if (bytes > Options.MaxTotalImageBytes - ImageBytes) throw Limit(nameof(PublisherLoadOptions.MaxTotalImageBytes), Options.MaxTotalImageBytes, "Publisher total image byte limit exceeded.");
        ImageBytes += bytes;
    }
    internal void AccountImageStoreEntry() {
        Token.ThrowIfCancellationRequested();
        if (++_imageStoreEntries > Options.Limits.MaxItems) throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher image store entry limit exceeded.");
    }
    internal void AccountImageProcessing(int bytes) {
        Token.ThrowIfCancellationRequested();
        if (bytes > Options.Limits.MaxInputBytes - _imageProcessingBytes) throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxInputBytes), Options.Limits.MaxInputBytes, "Publisher image processing byte limit exceeded.");
        _imageProcessingBytes += bytes;
    }
    internal long RemainingImageProcessingPixels => Options.MaxImageProcessingPixels - _imageProcessingPixels;
    internal void AccountImageProcessingPixels(long pixels) {
        Token.ThrowIfCancellationRequested();
        if (pixels > RemainingImageProcessingPixels) throw Limit(nameof(PublisherLoadOptions.MaxImageProcessingPixels), Options.MaxImageProcessingPixels, "Publisher image processing pixel limit exceeded.");
        _imageProcessingPixels += pixels;
    }
    internal void AccountTextLayout(int characters) {
        Token.ThrowIfCancellationRequested();
        if (characters > Options.Limits.MaxTextCharacters - _textLayoutCharacters)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxTextCharacters), Options.Limits.MaxTextCharacters, "Publisher text layout character work limit exceeded.");
        _textLayoutCharacters += characters;
    }
    internal void AccountTableModel(int items) {
        Token.ThrowIfCancellationRequested();
        if (items > Options.Limits.MaxItems - _tableModelItems)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher table model item limit exceeded.");
        _tableModelItems += items;
    }
    internal void AccountTableText(long characters) {
        Token.ThrowIfCancellationRequested();
        if (characters > Options.Limits.MaxTextCharacters - _tableModelCharacters)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxTextCharacters), Options.Limits.MaxTextCharacters, "Publisher table model text limit exceeded.");
        _tableModelCharacters += characters;
    }
    internal void AccountParsedGradientStops(int count) {
        Token.ThrowIfCancellationRequested();
        if (count > Options.Limits.MaxItems - _parsedGradientStops)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher parsed gradient stop limit exceeded.");
        _parsedGradientStops += count;
    }
    internal void AccountPathWork(int items) {
        Token.ThrowIfCancellationRequested();
        if (items > Options.Limits.MaxItems - _pathWorkItems)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher custom path item work limit exceeded.");
        _pathWorkItems += items;
    }
    private void AccountPathProjection(int commands) {
        _projectedPathCommands += commands;
        if (_projectedPathCommands > Options.Limits.MaxItems)
            throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher projected path command work limit exceeded.");
    }
    internal void AccountProjection(OfficeIMO.Drawing.OfficeDrawing drawing) {
        foreach (OfficeIMO.Drawing.OfficeDrawingElement element in drawing.Elements) {
            Token.ThrowIfCancellationRequested();
            if (++_projectedElements > Options.Limits.MaxItems) throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher projected drawing element limit exceeded.");
            if (element is OfficeIMO.Drawing.OfficeDrawingImage image) AccountImage(image.EncodedBytes.Length);
            if (element is OfficeIMO.Drawing.OfficeDrawingShape shape) {
                AccountPathProjection(shape.Shape.PathCommands.Count);
                _projectedGradientStops += (shape.Shape.FillGradient?.Stops.Count ?? 0) + (shape.Shape.FillRadialGradient?.Stops.Count ?? 0)
                    + (shape.Shape.StrokeGradient?.Stops.Count ?? 0) + (shape.Shape.StrokeRadialGradient?.Stops.Count ?? 0);
                if (_projectedGradientStops > Options.Limits.MaxItems)
                    throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxItems), Options.Limits.MaxItems, "Publisher projected gradient stop work limit exceeded.");
            }
            if (element is OfficeIMO.Drawing.OfficeDrawingRichText text) {
                long characters = text.Paragraphs.Count != 0 ? text.Paragraphs.Sum(paragraph => paragraph.Runs.Sum(run => (long)run.Text.Length)
                    + (paragraph.Label?.Run.Text.Length ?? 0))
                    : text.Runs.Sum(run => (long)run.Text.Length);
                _projectedCharacters += characters;
                if (_projectedCharacters > Options.Limits.MaxTextCharacters) throw Limit(nameof(OfficeIMO.Legacy.LegacyImportLimits.MaxTextCharacters), Options.Limits.MaxTextCharacters, "Publisher projected text character limit exceeded.");
            }
            if (element is OfficeIMO.Drawing.OfficeDrawingGroup group) {
                AccountPathProjection(group.ClipPath.Commands.Count); AccountProjection(group.InnerDrawing);
            }
            if (element is OfficeIMO.Drawing.OfficeDrawingEffectGroup transformed) AccountProjection(transformed.InnerDrawing);
        }
    }
    internal void Add(string code, string message, OfficeConversionLossKind kind, string? location = null) {
        if (_diagnosticKeys.Add(code + "\n" + location))
            _diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(code, kind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning, message, location, "OfficeIMO.Publisher", kind));
    }
}

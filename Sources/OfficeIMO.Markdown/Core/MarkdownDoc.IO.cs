#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown;

public partial class MarkdownDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Markdown;

    private System.IO.Stream? _destinationStream;

    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);
    private string? _filePath;

    /// <summary>Gets the associated path, or null for an in-memory document.</summary>
    public string? FilePath => _filePath;
    /// <summary>Gets the source syntax and transform snapshot, when the document was parsed.</summary>
    public MarkdownParseInfo? ParseInfo {
        get {
            EnsureSourceInformation();
            return _parseResult;
        }
    }

    /// <summary>Parses Markdown text into the document model.</summary>
    /// <param name="text">The Markdown text.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Checked before parsing starts.</param>
    public static MarkdownDocument Parse(string text, MarkdownLoadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return options?.OnReport == null ? ParseCore(text, options) : ParseReported(text, options);
    }

    private static MarkdownDocument ParseReported(string text, MarkdownLoadOptions options) =>
        OfficeReportDelivery.Load(options.OnReport, () => ParseCore(text, options),
            static (document, elapsed) => CreateLoadReport(document, "Markdown", elapsed), static document => document.Dispose());

    private static OfficeConversionReport CreateLoadReport(MarkdownDocument document, string source, TimeSpan elapsed) =>
        new OfficeConversionReport(source, "Markdown", itemsWritten: document.Blocks.Count, elapsed: elapsed);

    private static MarkdownDocument ParseCore(string markdown, MarkdownLoadOptions? options) =>
        options?.CaptureSyntaxTree == false ? MarkdownReader.ParseSemantic(markdown, options) : MarkdownReader.Parse(markdown, options);

    /// <summary>Parses inline Markdown without interpreting block syntax.</summary>
    /// <param name="text">Inline Markdown text, or null for an empty sequence.</param>
    /// <param name="options">Options controlling inline interpretation.</param>
    /// <returns>The parsed sequence of inline nodes.</returns>
    public static InlineSequence ParseInline(string? text, MarkdownLoadOptions? options = null) =>
        MarkdownReader.ParseInlineText(text, options);

    /// <summary>Loads Markdown from a path and associates it for subsequent saves.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Reader settings and input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load before the text is parsed.</param>
    public static MarkdownDocument Load(string path, MarkdownLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            MarkdownDocument document = LoadCore(stream, options, cancellationToken);
            document._filePath = Path.GetFullPath(path);
            return document;
        }, (document, elapsed) => CreateLoadReport(document, document._filePath!, elapsed), static document => document.Dispose());

    /// <summary>Loads Markdown from a caller-owned stream, preserving seekable stream position.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Reader settings and input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load before the text is parsed.</param>
    public static MarkdownDocument Load(Stream stream, MarkdownLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => LoadCore(stream, options, cancellationToken),
            (document, elapsed) => CreateLoadReport(document, "Markdown", elapsed), static document => document.Dispose());

    internal const string LimitOwner = "markdown";

    private static MarkdownDocument LoadCore(Stream stream, MarkdownLoadOptions? options, CancellationToken cancellationToken) {
        byte[] bytes = OfficeInvalidFile.ReadLimited(LimitOwner, () => OfficeStreamReader.ReadAllBytes(stream, cancellationToken,
            options?.MaxInputBytes ?? MarkdownLoadOptions.DefaultMaxInputBytes));
        cancellationToken.ThrowIfCancellationRequested();
        return ParseCore(DecodeText(bytes, options?.Encoding ?? Utf8WithoutBom), options);
    }

    /// <summary>Asynchronously loads a Markdown file and associates its path.</summary>
    public static Task<MarkdownDocument> LoadAsync(string path, MarkdownLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true);
            MarkdownDocument document = await LoadCoreAsync(stream, options, cancellationToken).ConfigureAwait(false);
            document._filePath = Path.GetFullPath(path);
            return document;
        }, (document, elapsed) => CreateLoadReport(document, document._filePath!, elapsed), static document => document.Dispose());

    /// <summary>Asynchronously loads Markdown from a caller-owned stream.</summary>
    public static Task<MarkdownDocument> LoadAsync(Stream stream, MarkdownLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, () => LoadCoreAsync(stream, options, cancellationToken),
            (document, elapsed) => CreateLoadReport(document, "Markdown", elapsed), static document => document.Dispose());

    private static async Task<MarkdownDocument> LoadCoreAsync(Stream stream, MarkdownLoadOptions? options, CancellationToken cancellationToken) {
        options = (options ?? new MarkdownLoadOptions()).Clone();
        byte[] bytes = await OfficeInvalidFile.ReadLimitedAsync(LimitOwner, () => OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken,
            options.MaxInputBytes)).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return ParseCore(DecodeText(bytes, options?.Encoding ?? Utf8WithoutBom), options);
    }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(_filePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = MarkdownSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("Markdown", path, options, Blocks.Count, saved => Encode(options, saved, cancellationToken), cancellationToken);
        _filePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = MarkdownSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("Markdown", stream, options, Blocks.Count, saved => Encode(options, saved, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(_filePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = MarkdownSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("Markdown", path, options, Blocks.Count, saved => Encode(options, saved, cancellationToken), cancellationToken).ConfigureAwait(false);
        _filePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = MarkdownSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("Markdown", stream, options, Blocks.Count, saved => Encode(options, saved, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(MarkdownSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = MarkdownSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options, new OfficeSaveReport("Markdown"), cancellationToken), options);
    }

    private byte[] Encode(MarkdownSaveOptions options, OfficeSaveReport saved, CancellationToken cancellationToken) {
        byte[] bytes = Encode(options, cancellationToken, out OfficeConversionReport written);
        saved.Add(written.Diagnostics);
        return bytes;
    }

    private byte[] Encode(MarkdownSaveOptions options, CancellationToken cancellationToken, out OfficeConversionReport written) {
        written = AssessNativeSave(options);
        if (options.LossPolicy == OfficeLossPolicy.Fail) written.ThrowIfLoss();
        byte[] bytes = OfficeOutputBytes.Encode(WriteMarkdown(options, cancellationToken), options.Encoding ?? Utf8WithoutBom, options, "Markdown", out OfficeDiagnostic? loss);
        if (loss != null) written = written.WithAddedDiagnostics(new[] { loss });
        return bytes;
    }

    /// <summary>Encodes the document and reports what the writer dropped, for a conversion that returns one report.</summary>
    internal (byte[] Bytes, OfficeConversionReport Written) ToBytesWithReport(MarkdownSaveOptions? options, CancellationToken cancellationToken) {
        options = MarkdownSaveOptions.Snapshot(options);
        byte[] bytes = Encode(options, cancellationToken, out OfficeConversionReport written);
        return (OfficeOutputBytes.Check(bytes, options), written);
    }

    internal OfficeConversionReport AssessNativeSave(MarkdownSaveOptions? options) {
        var diagnostics = new List<OfficeDiagnostic>();
        if (options?.FrontMatterRendering == MarkdownMetadataRenderingMode.Omit && HasDocumentHeader)
            diagnostics.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ContentOmitted, OfficeDiagnosticSeverity.Warning,
                "Native save would omit document front matter.", "FrontMatter", "Markdown", OfficeConversionLossKind.Omission));
        if (options?.AbbreviationDefinitionRendering == MarkdownMetadataRenderingMode.Omit && ParseOwnedAbbreviationDefinitions?.Count > 0)
            diagnostics.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ContentOmitted, OfficeDiagnosticSeverity.Warning,
                "Native save would omit abbreviation definitions.", "Abbreviations", "Markdown", OfficeConversionLossKind.Omission));
        return new OfficeConversionReport("Markdown", "Markdown", diagnostics: diagnostics);
    }

    private static string DecodeText(byte[] bytes, Encoding encoding) {
        using var stream = new MemoryStream(bytes, writable: false);
        using var reader = new StreamReader(stream, encoding, true, 1024, false);
        return reader.ReadToEnd();
    }

    /// <summary>Completes this in-memory document's lifetime without closing caller-owned streams.</summary>
    public void Dispose() { }
}

using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter;

public sealed partial class JupyterDocument {
    /// <summary>Loads an nbformat 4 or legacy nbformat 3 notebook from a file.</summary>
    public static JupyterDocument Load(string path, JupyterLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Jupyter, options?.OnReport, () => {
        string sourcePath = GetPath(path);
        cancellationToken.ThrowIfCancellationRequested();
        using FileStream source = File.OpenRead(sourcePath);
        return LoadStream(source, sourcePath, (options ?? new()).Snapshot(), cancellationToken);
    }, static document => document.Diagnostics);

    /// <summary>Loads a notebook from the current position of a readable stream, leaving it open.</summary>
    public static JupyterDocument Load(Stream stream, JupyterLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Jupyter, options?.OnReport, () => LoadStream(stream, null, (options ?? new()).Snapshot(), cancellationToken), static document => document.Diagnostics);

    /// <summary>Loads an independent snapshot of UTF-8 notebook bytes.</summary>
    public static JupyterDocument Load(ReadOnlyMemory<byte> bytes, JupyterLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Jupyter, options?.OnReport, () => LoadBytes(bytes, (options ?? new()).Snapshot(), takeOwnership: false, cancellationToken), static document => document.Diagnostics);

    /// <summary>Loads a notebook asynchronously from a file.</summary>
    public static Task<JupyterDocument> LoadAsync(string path, JupyterLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Jupyter, options?.OnReport, async () => {
        string sourcePath = GetPath(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read,
            bufferSize: 4096, useAsync: true);
        return await LoadStreamAsync(source, sourcePath, (options ?? new()).Snapshot(), cancellationToken).ConfigureAwait(false);
    }, static document => document.Diagnostics);

    /// <summary>Loads a notebook asynchronously from the current stream position, leaving the stream open.</summary>
    public static Task<JupyterDocument> LoadAsync(Stream stream, JupyterLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Jupyter, options?.OnReport, () => LoadStreamAsync(stream, null, (options ?? new()).Snapshot(), cancellationToken), static document => document.Diagnostics);

    // The Reader owns the immutable bytes and projects only the inspected cells and outputs.
    internal static JupyterDocument LoadForReader(byte[] bytes, int maxCells, int maxOutputsPerCell,
        CancellationToken cancellationToken) {
        var options = new JupyterLoadOptions { MaxInputBytes = Math.Max(1L, bytes.LongLength) };
        return LoadBytes(bytes, options, takeOwnership: true, cancellationToken, (maxCells, maxOutputsPerCell));
    }

    private static JupyterDocument LoadStream(Stream stream, string? path, JupyterLoadOptions options,
        CancellationToken cancellationToken) {
        using var bounded = new JupyterInputStream(stream, options.MaxInputBytes, cancellationToken);
        using MemoryStream input = JupyterInputStream.CreateBuffer(stream);
        bounded.CopyTo(input);
        return LoadBytes(input.GetBuffer().AsMemory(0, (int)input.Length), options, takeOwnership: true, cancellationToken, path: path);
    }

    private static async Task<JupyterDocument> LoadStreamAsync(Stream stream, string? path, JupyterLoadOptions options,
        CancellationToken cancellationToken) {
        using var bounded = new JupyterInputStream(stream, options.MaxInputBytes, cancellationToken);
        using MemoryStream input = JupyterInputStream.CreateBuffer(stream);
        await bounded.CopyToAsync(input, 81920, cancellationToken).ConfigureAwait(false);
        return LoadBytes(input.GetBuffer().AsMemory(0, (int)input.Length), options, takeOwnership: true, cancellationToken, path: path);
    }

    private static JupyterDocument LoadBytes(ReadOnlyMemory<byte> bytes, JupyterLoadOptions options,
        bool takeOwnership, CancellationToken cancellationToken, (int MaxCells, int MaxOutputsPerCell)? projection = null, string? path = null) {
        cancellationToken.ThrowIfCancellationRequested();
        if (bytes.Length > options.MaxInputBytes) throw JupyterInputStream.InputLimit(options.MaxInputBytes);
        ReadOnlySpan<byte> span = bytes.Span;
        if (span.Length >= 3 && span[0] == 0xEF && span[1] == 0xBB && span[2] == 0xBF) {
            bytes = bytes.Slice(3);
        }
        JupyterInputStream.CheckText(bytes);
        if (!takeOwnership) bytes = bytes.ToArray();
        return FinishLoad(ParseJson(bytes, options, out OfficeDiagnostic? replacedValues), path, options, replacedValues, cancellationToken, projection);
    }

    private static JsonDocument ParseJson(ReadOnlyMemory<byte> bytes, JupyterLoadOptions options, out OfficeDiagnostic? replacedValues) {
        replacedValues = null;
        var jsonOptions = new JsonDocumentOptions { MaxDepth = options.MaxJsonDepth };
        try {
            return JsonDocument.Parse(bytes, jsonOptions);
        } catch (JsonException error) {
            byte[]? replaced = JupyterNonFiniteNumbers.Replace(bytes.Span, out int notANumberCount);
            if (replaced == null) throw InvalidJson(error, options);
            try {
                JsonDocument json = JsonDocument.Parse(replaced, jsonOptions);
                if (notANumberCount > 0) {
                    replacedValues = new OfficeDiagnostic("notebook-not-a-number", OfficeDiagnosticSeverity.Warning,
                        $"The notebook holds {notANumberCount.ToString(CultureInfo.InvariantCulture)} NaN values, which JSON cannot represent. They are read, and saved again, as null.");
                }
                return json;
            } catch (JsonException replacedError) {
                throw InvalidJson(replacedError, options);
            }
        }
    }

    // The JSON parser reports nesting beyond its setting like a syntax error and tells them apart only in the message.
    private static Exception InvalidJson(JsonException error, JupyterLoadOptions options) =>
        error.Message.IndexOf("maximum configured depth", StringComparison.Ordinal) >= 0
            ? new OfficeLimitExceededException(OfficeLimitOwners.Jupyter, nameof(options.MaxJsonDepth), options.MaxJsonDepth,
                message: "Notebook JSON is nested beyond the configured depth.", innerException: error)
            : new InvalidDataException("Notebook input is not valid UTF-8 JSON.", error);

    private static JupyterDocument FinishLoad(JsonDocument json, string? path, JupyterLoadOptions options,
        OfficeDiagnostic? replacedValues, CancellationToken cancellationToken, (int MaxCells, int MaxOutputsPerCell)? projection = null) {
        try {
            cancellationToken.ThrowIfCancellationRequested();
            JsonElement root = json.RootElement;
            if (root.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Notebook JSON must be an object.");
            int? major = ReadVersion(root, "nbformat");
            int? minor = ReadVersion(root, "nbformat_minor");
            if (major is not (null or 3 or 4)) throw new NotSupportedException($"Notebook version {major} is not supported.");
            var document = new JupyterDocument(path, json, major, minor);
            var diagnostics = new List<OfficeDiagnostic>();
            List<JsonElement> sourceCells = JupyterParser.ReadSourceCells(root, document.NbFormat, projection?.MaxCells ?? options.MaxCells,
                projection.HasValue, cancellationToken, diagnostics, out int sourceCellCount);
            document.SourceCellCount = sourceCellCount;
            document._cells.AddRange(JupyterParser.ReadCells(sourceCells, document.NbFormat, document.NbFormatMinor,
                options, projection?.MaxOutputsPerCell, cancellationToken, diagnostics));
            if (document.NbFormat == 4) {
                var validation = new JupyterStructureValidation(diagnostics);
                validation.CheckSourceRoot(root, options.RequireValidStructure);
                bool allowOpaqueMime = document.NbFormatMinor > CurrentMinor;
                foreach (JupyterCell cell in document._cells) {
                    cancellationToken.ThrowIfCancellationRequested();
                    validation.CheckSourceCell(cell, options.RequireValidStructure, allowOpaqueMime, cancellationToken);
                }
                if (options.RequireValidStructure && diagnostics.Count != 0) {
                    throw new OfficeConversionException("The notebook does not have the requested v4 field structure.",
                        new OfficeConversionReport("Jupyter Notebook", "Jupyter Notebook", diagnostics: diagnostics));
                }
            }
            // Added after the structure check: the values are no structural problem.
            if (replacedValues != null) diagnostics.Add(replacedValues);
            document.Diagnostics = diagnostics.AsReadOnly();
            return document;
        } catch (InvalidOperationException error) when (error is not OfficeConversionException) {
            // A property name can hold an escaped half of a surrogate pair, which no string can represent.
            json.Dispose();
            throw new InvalidDataException("Notebook JSON has a property name that is not valid text.", error);
        } catch {
            json.Dispose();
            throw;
        }
    }

    private static int? ReadVersion(JsonElement root, string name) {
        if (!root.TryGetProperty(name, out JsonElement value)) return null;
        if (value.ValueKind != JsonValueKind.Number || !value.TryGetInt32(out int version) || version < 0) {
            throw new InvalidDataException($"Notebook {name} must be a nonnegative integer.");
        }
        return version;
    }
}

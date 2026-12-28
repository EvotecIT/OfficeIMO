using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter;

public sealed partial class JupyterDocument {
    private System.IO.Stream? _destinationStream;

    private const int FlushThreshold = 128 * 1024;

    /// <summary>Saves the notebook back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what nbformat 4 could not carry.</returns>
    public OfficeConversionReport Save(JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(RequirePath(), options, cancellationToken);

    /// <summary>Saves the notebook to a file. The file is replaced only once the whole notebook is written.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what nbformat 4 could not carry.</returns>
    public OfficeConversionReport Save(string path, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "Jupyter Notebook", new[] { ".ipynb" }, _path);
        string destination = GetPath(path);
        var saved = new OfficeSaveReport("Jupyter Notebook");
        JupyterSaveOptions effective = PrepareSave(options, saved, cancellationToken);
        OfficeFileCommit.WriteAtomically(destination, output => Write(output, effective, cancellationToken), cancellationToken,
            OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict)));
        _path = destination;
        _destinationStream = null;
        return saved.ToPath(destination, _cells.Count);
    }

    /// <summary>Saves the notebook to a stream, which stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what nbformat 4 could not carry.</returns>
    public OfficeConversionReport Save(Stream stream, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        var saved = new OfficeSaveReport("Jupyter Notebook");
        JupyterSaveOptions effective = PrepareSave(options, saved, cancellationToken);
        OfficeStreamWriter.Write(stream, output => Write(output, effective, cancellationToken), cancellationToken);
        return saved.ToStream("IPYNB", _cells.Count);
    }

    /// <summary>Asynchronously saves the notebook back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what nbformat 4 could not carry.</returns>
    public Task<OfficeConversionReport> SaveAsync(JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(RequirePath(), options, cancellationToken);

    /// <summary>Asynchronously saves the notebook to a file. The file is replaced only once the whole notebook is written.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what nbformat 4 could not carry.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "Jupyter Notebook", new[] { ".ipynb" }, _path);
        string destination = GetPath(path);
        var saved = new OfficeSaveReport("Jupyter Notebook");
        JupyterSaveOptions effective = PrepareSave(options, saved, cancellationToken);
        await OfficeFileCommit.WriteAtomicallyAsync(destination, (output, token) => WriteAsync(output, effective, token), cancellationToken,
            OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict))).ConfigureAwait(false);
        _path = destination;
        _destinationStream = null;
        return saved.ToPath(destination, _cells.Count);
    }

    /// <summary>Asynchronously saves the notebook to a stream, which stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what nbformat 4 could not carry.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        var saved = new OfficeSaveReport("Jupyter Notebook");
        JupyterSaveOptions effective = PrepareSave(options, saved, cancellationToken);
        await OfficeStreamWriter.WriteAsync(stream, (output, token) => WriteAsync(output, effective, token), cancellationToken).ConfigureAwait(false);
        return saved.ToStream("IPYNB", _cells.Count);
    }

    /// <summary>Returns the notebook as UTF-8 bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        using var destination = new MemoryStream();
        Save(destination, options, cancellationToken);
        return destination.ToArray();
    }

    private JupyterSaveOptions PrepareSave(JupyterSaveOptions? options, OfficeSaveReport saved, CancellationToken cancellationToken) {
        CheckDisposed();
        cancellationToken.ThrowIfCancellationRequested();
        JupyterSaveOptions effective = JupyterSaveOptions.Snapshot(options);
        var diagnostics = new List<OfficeDiagnostic>();
        var validation = new JupyterStructureValidation(diagnostics);
        validation.CheckSaveRoot(Root, Metadata, _editedMetadataKeys, effective.PreserveMalformedSource);
        bool legacy = NbFormat == 3;
        bool allowOpaqueMime = !legacy && NbFormatMinor > CurrentMinor;
        for (int i = 0; i < _cells.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            validation.CheckSaveCell(_cells[i], i, legacy, effective.PreserveMalformedSource, allowOpaqueMime, cancellationToken);
        }
        foreach (OfficeDiagnostic finding in Diagnostics) {
            if (JupyterStructureValidation.IsStructureFinding(finding)) continue;
            if (effective.LossPolicy == OfficeLossPolicy.Fail && finding.LossKind != OfficeConversionLossKind.None) diagnostics.Add(finding);
            else saved.Add(finding);
        }
        if (diagnostics.Count != 0) {
            new OfficeConversionReport("Jupyter Notebook", "Jupyter Notebook", diagnostics: diagnostics).ThrowIfLoss();
        }
        return effective;
    }

    private void Write(Stream stream, JupyterSaveOptions options, CancellationToken cancellationToken) {
        using var limited = LimitOutput(stream, options);
        using Utf8JsonWriter writer = OpenWriter(limited, options);
        try {
            WriteHeader(writer);
            foreach (JupyterCell cell in _cells) {
                cancellationToken.ThrowIfCancellationRequested();
                JupyterWriter.WriteCell(writer, cell, NbFormat == 3, cancellationToken);
                if (writer.BytesPending >= FlushThreshold) writer.Flush();
            }
            WriteFooter(writer);
            cancellationToken.ThrowIfCancellationRequested();
            writer.Flush();
        } finally {
            // Keep disposal from retrying a failed or canceled flush against the destination.
            writer.Reset(Stream.Null);
        }
    }

    private async Task WriteAsync(Stream stream, JupyterSaveOptions options, CancellationToken cancellationToken) {
        using var limited = LimitOutput(stream, options);
        using Utf8JsonWriter writer = OpenWriter(limited, options);
        try {
            WriteHeader(writer);
            foreach (JupyterCell cell in _cells) {
                cancellationToken.ThrowIfCancellationRequested();
                JupyterWriter.WriteCell(writer, cell, NbFormat == 3, cancellationToken);
                if (writer.BytesPending >= FlushThreshold) await writer.FlushAsync(cancellationToken).ConfigureAwait(false);
            }
            WriteFooter(writer);
            await writer.FlushAsync(cancellationToken).ConfigureAwait(false);
        } finally {
            // Disposal flushes its target synchronously. Detach the stream and discard any unwritten data.
            writer.Reset(Stream.Null);
        }
    }

    private static OfficeLimitedWriteStream LimitOutput(Stream stream, JupyterSaveOptions options) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The notebook destination must be writable.", nameof(stream));
        return new OfficeLimitedWriteStream(stream, options.MaxOutputBytes, leaveOpen: true);
    }

    private static Utf8JsonWriter OpenWriter(Stream stream, JupyterSaveOptions options) {
        return new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = options.Indented });
    }

    /// <summary>Gets whether the native writer retains opaque root properties that other formats may omit.</summary>
    internal bool HasAdditionalSourceProperties => _json != null && Root.EnumerateObject().Any(IsAdditionalSourceProperty);

    private bool IsAdditionalSourceProperty(JsonProperty property) =>
        property.Name is not ("nbformat" or "nbformat_minor" or "metadata" or "cells") &&
        !(NbFormat == 3 && property.NameEquals("worksheets"));

    private void WriteHeader(Utf8JsonWriter writer) {
        writer.WriteStartObject();
        JupyterJson.CopyProperties(writer, Root, IsAdditionalSourceProperty);
        writer.WriteNumber("nbformat", 4);
        writer.WriteNumber("nbformat_minor", NbFormat == 3 ? CurrentMinor : Math.Max(CurrentMinor, NbFormatMinor));
        if (_editedMetadataKeys != null || !JupyterJson.WriteOriginal(writer, "metadata", JupyterJson.Property(Root, "metadata"))) {
            JupyterJson.WriteMap(writer, "metadata", Metadata);
        }
        writer.WriteStartArray("cells");
    }

    private static void WriteFooter(Utf8JsonWriter writer) {
        writer.WriteEndArray();
        writer.WriteEndObject();
    }

    private string RequirePath() => _path ?? throw new InvalidOperationException("This notebook has no default save destination.");
}

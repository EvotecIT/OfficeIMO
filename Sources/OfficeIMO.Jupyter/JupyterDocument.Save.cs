using OfficeIMO.Core.Internal;

namespace OfficeIMO.Jupyter;

public sealed partial class JupyterDocument {
    private const int FlushThreshold = 128 * 1024;

    /// <summary>Saves to the path supplied to Create or Load.</summary>
    public void Save(JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(RequirePath(), options, cancellationToken);

    /// <summary>Writes a notebook file and publishes it after serialization succeeds.</summary>
    public void Save(string path, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        string destination = GetPath(path);
        JupyterSaveOptions effective = PrepareSave(options, cancellationToken);
        OfficeFileCommit.WriteAtomically(destination, output => Write(output, effective, cancellationToken), cancellationToken,
            OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict)));
    }

    /// <summary>Writes an nbformat 4 notebook at the stream's current position, leaving the stream open.</summary>
    public void Save(Stream stream, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Write(stream, PrepareSave(options, cancellationToken), cancellationToken);

    /// <summary>Asynchronously saves to the path supplied to Create or Load.</summary>
    public Task SaveAsync(JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(RequirePath(), options, cancellationToken);

    /// <summary>Asynchronously writes a notebook file and publishes it after serialization succeeds.</summary>
    public async Task SaveAsync(string path, JupyterSaveOptions? options = null,
        CancellationToken cancellationToken = default) {
        string destination = GetPath(path);
        JupyterSaveOptions effective = PrepareSave(options, cancellationToken);
        await OfficeFileCommit.WriteAtomicallyAsync(destination, (output, token) => WriteAsync(output, effective, token),
            cancellationToken, OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict))).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes a notebook at the stream's current position, leaving it open.</summary>
    public Task SaveAsync(Stream stream, JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteAsync(stream, PrepareSave(options, cancellationToken), cancellationToken);

    /// <summary>Returns the serialized notebook as UTF-8 bytes.</summary>
    public byte[] ToBytes(JupyterSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using var destination = new MemoryStream();
        Save(destination, options, cancellationToken);
        return destination.ToArray();
    }

    private JupyterSaveOptions PrepareSave(JupyterSaveOptions? options, CancellationToken cancellationToken) {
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
        if (effective.LossPolicy == OfficeLossPolicy.Fail) {
            diagnostics.AddRange(Diagnostics.Where(static diagnostic => !JupyterStructureValidation.IsStructureFinding(diagnostic)));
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

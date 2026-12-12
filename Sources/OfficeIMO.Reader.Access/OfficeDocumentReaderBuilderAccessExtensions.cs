namespace OfficeIMO.Reader.Access;

/// <summary>Registers native Access inventory and bounded local table projection.</summary>
public static class OfficeDocumentReaderBuilderAccessExtensions {
    /// <summary>Stable Access adapter identifier.</summary>
    public const string HandlerId = "officeimo.reader.access";

    /// <summary>Adds MDB and ACCDB input. No queries, linked tables, VBA or macros are executed.</summary>
    public static OfficeDocumentReaderBuilder AddAccessHandler(this OfficeDocumentReaderBuilder builder,
        ReaderAccessOptions? options = null, bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        var settings = (options ?? new ReaderAccessOptions()).Snapshot();
        long maximum = new global::OfficeIMO.Access.AccessLoadOptions().MaxInputBytes;
        OfficeDocumentReadResult ReadPath(string path, ReaderOptions reader, CancellationToken token) =>
            AccessReaderAdapter.Project(DocumentReaderEngine.ReadAdapterInput(path, reader, token, maximum), reader, settings, token);
        OfficeDocumentReadResult ReadStream(Stream stream, string? name, ReaderOptions reader, CancellationToken token) =>
            AccessReaderAdapter.Project(DocumentReaderEngine.ReadAdapterInput(stream, name ?? "database", reader, token, maximum), reader, settings, token);
        return builder.AddHandler(new ReaderHandlerRegistration {
            Id = HandlerId, Origin = ReaderHandlerOrigin.OfficeIMO, Kind = ReaderInputKind.Access,
            DisplayName = "Access Reader", Description = "Inert Access inventory and selected scalar table rows.",
            Extensions = new[] { ".mdb", ".accdb" }, DefaultMaxInputBytes = maximum, MaxInputBytesCeiling = maximum,
            SourceHashBehavior = ReaderSourceHashBehavior.HandlerManaged, WarningBehavior = ReaderWarningBehavior.Mixed,
            DeterministicOutput = true, ReadDocumentPath = ReadPath, ReadDocumentStream = ReadStream,
            ReadPath = (path, reader, token) => ReadPath(path, reader, token).Chunks,
            ReadStream = (stream, name, reader, token) => ReadStream(stream, name, reader, token).Chunks
        }, replaceExisting);
    }
}

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    private static bool IsRegisteredDirectoryBundle(string path) =>
        TryResolveCustomHandlerByPath(NormalizeDirectoryPackagePath(path), out ReaderHandlerDescriptor handler)
        && handler.ReadDirectoryBundle != null;

    private static string NormalizeDirectoryPackagePath(string path) {
        string full = Path.GetFullPath(path);
        int rootLength = (Path.GetPathRoot(full) ?? string.Empty).Length;
        int length = full.Length;
        while (length > rootLength && (full[length - 1] == Path.DirectorySeparatorChar
            || full[length - 1] == Path.AltDirectorySeparatorChar)) length--;
        return full.Substring(0, length);
    }

    private static OfficeDocumentReadResult ReadDirectoryBundle(string path,
        ReaderOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        path = NormalizeDirectoryPackagePath(path);
        if (!TryResolveCustomHandlerByPath(path, out ReaderHandlerDescriptor handler)
            || handler.ReadDirectoryBundle == null) {
            throw new IOException($"'{path}' is a directory. Use {nameof(ReadFolder)}(...) to ingest directories.");
        }
        ReaderOptions effective = NormalizeOptions(options);
        ValidateProjection(handler, effective, path);
        using var readScope = ReaderReadScope.Enter(effective);
        effective.MaxInputBytes = ResolveSelectedHandlerMaxInputBytes(handler, path, effective)
            ?? DefaultUnidentifiedStreamMaxInputBytes;
        OfficeDocumentReadResult result = ValidateDocumentResult(
            handler.ReadDirectoryBundle(path, effective, cancellationToken), handler.Id);
        cancellationToken.ThrowIfCancellationRequested();
        long? length = result.Source?.Length;
        if (length > effective.MaxInputBytes.Value) {
            throw ReaderLimit.Document("MaxInputBytes", effective.MaxInputBytes.Value, "The directory package exceeds the input limit.");
        }
        if (!length.HasValue || length.Value < 0) {
            throw new InvalidDataException("The directory-package handler must report a nonnegative source byte length.");
        }
        SourceInfo source = BuildSourceInfoFromPath(path, computeHash: false, cancellationToken);
        source.Length = length;
        source.SourceHash = effective.ComputeHashes ? result.Source?.SourceHash : null;
        if (effective.ComputeHashes && string.IsNullOrWhiteSpace(source.SourceHash)) {
            throw new InvalidDataException("The directory-package handler must supply a snapshot hash when ComputeHashes is enabled.");
        }
        return ReaderReadScope.Complete(ApplyDetectionDiagnostics(FinalizeHandlerDocumentResult(result, source, effective.ComputeHashes),
            DetectDirectoryBundle(path)));
    }

    private static ReaderDetectionResult DetectDirectoryBundle(string path) {
        path = NormalizeDirectoryPackagePath(path);
        if (!TryResolveCustomHandlerByPath(path, out ReaderHandlerDescriptor handler)
            || handler.ReadDirectoryBundle == null) {
            throw new IOException($"'{path}' is a directory without a registered document-package handler.");
        }
        ReaderDetectionResult result = BuildExtensionDetection(path);
        result.Evidence = result.Evidence.Concat(new[] { "directory-package-handler:" + handler.Id }).ToArray();
        return result;
    }
}

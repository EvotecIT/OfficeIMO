namespace OfficeIMO.Email;

internal static class ContentLineDocumentIO {
    /// <summary>Loads a document and reports what the reader found in its source.</summary>
    internal static T Load<T>(string format, ContentLineLoadOptions? options, Func<List<EmailDiagnostic>, T> read) {
        var diagnostics = new List<EmailDiagnostic>();
        return OfficeIMO.Core.Internal.OfficeReportDelivery.LoadValue(format, options?.OnReport, () => read(diagnostics),
            _ => EmailConversionReport.Project(diagnostics));
    }

    /// <summary>Adds what the reader found in a part of a message to the report of that message.</summary>
    internal static void AddAt(string location, IEnumerable<EmailDiagnostic> found, ICollection<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in found) {
            diagnostics.Add(new EmailDiagnostic(diagnostic.Code, diagnostic.Message, diagnostic.Severity, location, diagnostic.LossKind));
        }
    }

    internal static byte[] Read(string filePath, ContentLineLoadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (FileStream stream = File.OpenRead(filePath)) return Read(stream, options, cancellationToken);
    }

    internal static byte[] Read(Stream stream, ContentLineLoadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        return EmailByteReader.ReadAll(stream, options.MaxInputBytes,
            nameof(ContentLineLoadOptions.MaxInputBytes), cancellationToken);
    }

    internal static async Task<byte[]> ReadAsync(string filePath, ContentLineLoadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read,
            81920, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            return await ReadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        }
    }

    internal static Task<byte[]> ReadAsync(Stream stream, ContentLineLoadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        return EmailByteReader.ReadAllAsync(stream, options.MaxInputBytes,
            nameof(ContentLineLoadOptions.MaxInputBytes), cancellationToken);
    }
}

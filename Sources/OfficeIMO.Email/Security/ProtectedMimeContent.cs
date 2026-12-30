namespace OfficeIMO.Email;

/// <summary>Reads the message inside a signed or decrypted S/MIME or OpenPGP message.</summary>
internal static class ProtectedMimeContent {
    internal static EmailDocument? TryParse(byte[]? content, EmailLoadOptions? options, List<EmailDiagnostic> diagnostics,
        string failureCode, string location, CancellationToken cancellationToken = default) {
        if (content == null || content.Length == 0) return null;
        try {
            using EmailReadResult read = new EmailDocumentReader(options ?? EmailLoadOptions.Defaults).ReadDocument(content, cancellationToken);
            diagnostics.AddRange(read.Diagnostics);
            return read.Document;
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException { Owner: OfficeLimitOwners.Email } or NotSupportedException) {
            diagnostics.Add(new EmailDiagnostic(failureCode,
                "The protected MIME content was retained but could not be projected: " + exception.Message,
                OfficeDiagnosticSeverity.Warning, location));
            return null;
        }
    }
}

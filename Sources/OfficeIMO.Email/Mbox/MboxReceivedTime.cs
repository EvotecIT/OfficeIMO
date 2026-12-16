namespace OfficeIMO.Email;

/// <summary>
/// Carries a message's store received time in mbox when the MIME <c>Received</c> header does not hold it.
/// The value is an ISO 8601 round-trip timestamp, so it keeps the exact time and its original offset.
/// </summary>
internal static class MboxReceivedTime {
    internal const string HeaderName = "X-OfficeIMO-Received-Time";

    /// <summary>
    /// Replaces any earlier copy of the header and writes the document's received time when the first
    /// <c>Received</c> header does not already carry it exactly. Returns whether the header was written.
    /// </summary>
    internal static bool WriteToHeaders(EmailDocument document) {
        RemoveHeaders(document);
        if (!document.ReceivedDate.HasValue) return false;
        DateTimeOffset received = document.ReceivedDate.Value;
        DateTimeOffset? mimeReceived = MimeParser.ReadReceivedDate(document.Headers, new List<EmailDiagnostic>(), "export");
        if (mimeReceived.HasValue && mimeReceived.Value.UtcTicks == received.UtcTicks) return false;
        document.HeaderList.Add(new EmailHeader(HeaderName, Format(received)));
        return true;
    }

    /// <summary>Prefers the carried received time over the one read from the <c>Received</c> header.</summary>
    internal static void ApplyFromHeaders(EmailDocument document) {
        string? value = MimeHeaderParser.GetValue(document.Headers, HeaderName);
        if (string.IsNullOrWhiteSpace(value)) return;
        if (DateTimeOffset.TryParseExact(value!.Trim(), "o", CultureInfo.InvariantCulture, DateTimeStyles.None,
                out DateTimeOffset received)) {
            document.ReceivedDate = received;
        }
    }

    internal static string Format(DateTimeOffset value) => value.ToString("o", CultureInfo.InvariantCulture);

    private static void RemoveHeaders(EmailDocument document) {
        for (int index = document.Headers.Count - 1; index >= 0; index--) {
            if (string.Equals(document.Headers[index].Name, HeaderName, StringComparison.OrdinalIgnoreCase)) {
                document.HeaderList.RemoveAt(index);
            }
        }
    }
}

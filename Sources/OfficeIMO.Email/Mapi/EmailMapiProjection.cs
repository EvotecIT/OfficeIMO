namespace OfficeIMO.Email;

/// <summary>
/// Projects an already decoded set of MAPI properties onto the common <see cref="EmailDocument"/> model.
/// Container readers such as PST and OLM readers can use this entry point without duplicating MSG semantics.
/// </summary>
internal static class EmailMapiProjection {
    /// <summary>
    /// Applies common message fields, typed Outlook item fields, transport headers, and protection metadata to an
    /// existing document. Existing recipients and attachments are preserved.
    /// </summary>
    /// <param name="document">Document whose <see cref="EmailDocument.MapiProperties"/> have been decoded.</param>
    /// <param name="codePage">Preferred code page for legacy MAPI byte strings and HTML.</param>
    /// <param name="options">Reader safety limits used by derived-body projections.</param>
    /// <param name="location">Logical diagnostic location.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    /// <returns>The projected document and any structured diagnostics.</returns>
    public static EmailReadResult Project(
        EmailDocument document,
        int? codePage = null,
        EmailLoadOptions? options = null,
        string? location = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return new EmailReadResult(document, Project(document, codePage, options ?? EmailLoadOptions.Defaults, location,
            includePropertyValues: true, cancellationToken), 0);
    }

    /// <summary>
    /// Projects a document for a store reader. Without <paramref name="includePropertyValues"/> the values are not
    /// repeated in <see cref="EmailDocument.Properties"/>, which a summary never reads.
    /// </summary>
    internal static List<EmailDiagnostic> Project(EmailDocument document, int? codePage, EmailLoadOptions options,
        string? location, bool includePropertyValues, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailDiagnostic>();
        Apply(document, new MsgParserState(options, diagnostics, cancellationToken), codePage, location, includePropertyValues);
        return diagnostics;
    }

    internal static void Apply(EmailDocument document, MsgParserState state, int? codePage, string? location,
        bool includePropertyValues = true) {
        var encoding = MapiStringEncodingContext.FromCodePage(codePage);
        string sourceLocation = string.IsNullOrWhiteSpace(location) ? "mapi" : location!;

        document.OutlookCodePage = codePage ?? document.OutlookCodePage ?? encoding.PrimaryCodePage;
        MsgProjection.Apply(document, state, sourceLocation, encoding, includePropertyValues);
        if (document.Headers.Count > 0) {
            MsgProjection.ApplyTransportHeaderRecipients(document, state,
                string.Concat(sourceLocation, "/transport-headers"));
        }
        IcsCalendarCodec.ResolveSenders(document);
        EmailProtectionProjection.Apply(document, state.Diagnostics,
            string.Concat(sourceLocation, "/protection"));

    }
}

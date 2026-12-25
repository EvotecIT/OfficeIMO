using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using OfficeIMO.Html;

namespace OfficeIMO.Mhtml;

public sealed partial class MhtmlDocument {
    /// <summary>Inspects the HTML root of the loaded document for text that readers do not see but software does. The document is not changed.</summary>
    /// <param name="options">Inspection settings and limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    public OfficeContentSafetyReport InspectContentSafety(OfficeContentSafetyOptions? options = null, CancellationToken cancellationToken = default) =>
        InspectArchiveContentSafety(ArchiveBytes(cancellationToken), options ?? new OfficeContentSafetyOptions(), _mimeOptions, cancellationToken);

    private static OfficeContentSafetyReport InspectArchiveContentSafety(
        byte[] archiveBytes,
        OfficeContentSafetyOptions options,
        EmailLoadOptions? mimeOptions,
        CancellationToken cancellationToken) {
        OfficeContentSafetyInputGuard.ValidateBytes(archiveBytes, options);
        // An archive whose MIME structure cannot be read unambiguously is reported as a damaged MHTML file, whichever check
        // finds it. HTML the inspection cannot model still fails with InvalidDataException, as it does for other formats.
        using MhtmlDocument document = OfficeInvalidFile.Read(OfficeLimitOwners.Mhtml,
            () => LoadForContentSafety(archiveBytes, options, mimeOptions, cancellationToken));
        return InspectDocumentContentSafetyAsync(document, options, cancellationToken).GetAwaiter().GetResult();
    }

    // The archive as it was loaded, or as it would be saved when it was created in memory.
    private byte[] ArchiveBytes(CancellationToken cancellationToken) => _archiveBytes ?? ToBytes(cancellationToken: cancellationToken);

    /// <summary>
    /// Removes the selected findings from a copy of the loaded document and inspects the result again. The loaded document is
    /// not changed: <see cref="OfficeContentCleanupResult.Output"/> holds the cleaned file.
    /// </summary>
    /// <param name="selection">Findings from <see cref="InspectContentSafety"/> to remove.</param>
    /// <param name="options">Inspection limits and the signature policy, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the cleanup.</param>
    public OfficeContentCleanupResult RemoveSelectedContent(OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(selection);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        byte[] archiveBytes = ArchiveBytes(cancellationToken);
        OfficeContentSafetyInputGuard.ValidateBytes(archiveBytes, options.Inspection);
        // A second copy of the archive takes the change, so this document stays as it was loaded.
        using MhtmlDocument document = LoadForContentSafety(archiveBytes, options.Inspection, _mimeOptions, cancellationToken);
        HtmlRenderOptions renderOptions = CreateContentSafetyRenderOptions(document, options.Inspection);
        var part = new HtmlContentSafetyPackagePart("root", document.Html, "MHTML/Root", renderOptions);
        HtmlContentSafetyPackageCleanupResult cleaned = HtmlContentSafety.RemoveSelectedPackagePartsAsync(
            "MHTML",
            new[] { part },
            selection,
            options.Inspection,
            cancellationToken).GetAwaiter().GetResult();
        if (cleaned.Changes.Count == 0) {
            return new OfficeContentCleanupResult(archiveBytes, cleaned.Before, cleaned.Before, cleaned.Changes);
        }
        if (document._mimeDocument.Protection.IsProtected) {
            throw new InvalidOperationException(
                "MHTML cleanup cannot mutate a signed or encrypted MIME wrapper. Verify and unwrap or decrypt it before cleanup.");
        }
        EmailTransportIntegrity.EnsureMutationAllowed(document._mimeDocument, options.SignatureMutationPolicy);

        document._mimeDocument.Body.Html = cleaned.Parts["root"];
        document._mimeDocument.Body.PreserveHtmlMimeHeadersOnWrite = true;
        foreach (EmailAttachment attachment in document._mimeDocument.Attachments) {
            attachment.PreserveMimeHeadersOnWrite = true;
        }
        long outputLimit = Math.Min(options.Inspection.MaxInputBytes, options.Inspection.MaxExpandedPackageBytes);
        byte[] output = document.ToBytes(new MhtmlSaveOptions {
            SignatureMutationPolicy = options.SignatureMutationPolicy,
            MaxOutputBytes = outputLimit
        });
        OfficeContentSafetyReport after = InspectArchiveContentSafety(output, options.Inspection, _mimeOptions, cancellationToken);
        return new OfficeContentCleanupResult(output, cleaned.Before, after, cleaned.Changes);
    }

    private static MhtmlDocument LoadForContentSafety(
        byte[] archiveBytes,
        OfficeContentSafetyOptions options,
        EmailLoadOptions? mimeOptions,
        CancellationToken cancellationToken) {
        EmailLoadOptions readerOptions = IntersectReaderOptions(mimeOptions ?? EmailLoadOptions.Defaults, options);
        using var stream = new MemoryStream(archiveBytes, writable: false);
        MhtmlDocument document = Load(stream, new MhtmlLoadOptions { MimeOptions = readerOptions }, cancellationToken);
        if (document._mimeDocument.Body.HtmlMimeHeaders.Any(header => IsActiveContentSecurityPolicyHeader(header.Name))) {
            throw new InvalidDataException(
                "MHTML content-safety inspection cannot model an active Content Security Policy on the selected HTML root.");
        }
        if (!MimeTextCodec.IsSupportedTransferEncoding(document._mimeDocument.Body.HtmlTransferEncoding)
            || document._mimeDocument.Body.HtmlMimeTransferDecodingWasAmbiguous
            || (!string.IsNullOrWhiteSpace(document._mimeDocument.Body.HtmlCharset)
                && document._mimeDocument.Body.HtmlMimeDecodingWasAmbiguous)
            || document._mimeDocument.Body.HtmlWebDecodingWasAmbiguous) {
            throw new InvalidDataException(
                "MHTML content-safety inspection requires the selected HTML root to use an unambiguous supported MIME encoding.");
        }
        EmailDiagnostic? ambiguous = document.MimeDiagnostics.FirstOrDefault(diagnostic =>
            !IsOpaqueNestedMessageDiagnostic(diagnostic)
            && (diagnostic.Code == MhtmlDiagnosticCodes.DuplicateContentId
            || diagnostic.Code == MhtmlDiagnosticCodes.DuplicateContentLocation
            || diagnostic.Code == MhtmlDiagnosticCodes.DuplicateResourceIdentity
            || diagnostic.Code == MhtmlDiagnosticCodes.InvalidContentLocation
            || diagnostic.Code == MimeHeaderParser.DuplicateSingletonHeaderDiagnosticCode
            || diagnostic.Code == MimeHeaderParser.InvalidUtf8HeaderDiagnosticCode
            || diagnostic.Code == MimeHeaderParser.EncodedWordInStructuredHeaderDiagnosticCode
            || diagnostic.Code == MimeHeaderParser.InvalidFieldNameDiagnosticCode
            || diagnostic.Code == MimeValueParser.DuplicateSecurityParameterDiagnosticCode
            || diagnostic.Code == MimeValueParser.ParameterContinuationGapDiagnosticCode
            || diagnostic.Code == MimeValueParser.InvalidExtendedParameterDiagnosticCode
            || diagnostic.Code == MimeValueParser.SyntaxRecoveredDiagnosticCode
            || diagnostic.Code == MimeParser.MultipleHtmlBodyDiagnosticCode
            || diagnostic.Code == MimeParser.RelatedRootMissingDiagnosticCode
            || diagnostic.Code == MimeParser.RelatedRootNotHtmlDiagnosticCode
            || diagnostic.Code == MimeParser.RelatedRootTypeMismatchDiagnosticCode
            || diagnostic.Code == MimeParser.EmptyBoundaryDiagnosticCode
            || diagnostic.Code == MimeParser.InvalidBoundaryDiagnosticCode
            || diagnostic.Code == MimeParser.InvalidContentIdentifierDiagnosticCode
            || diagnostic.Code == MimeParser.UnmodeledAlternativeDiagnosticCode
            || diagnostic.Code == MimeParser.BoundaryNotClosedDiagnosticCode));
        if (ambiguous != null) {
            throw new InvalidDataException(
                "MHTML content-safety inspection requires unambiguous MIME content headers and embedded resource identities. " +
                ambiguous.Code + ": " + ambiguous.Message);
        }
        return document;
    }

    private static bool IsActiveContentSecurityPolicyHeader(string name) =>
        string.Equals(name, "Content-Security-Policy", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "X-Content-Security-Policy", StringComparison.OrdinalIgnoreCase)
        || string.Equals(name, "X-WebKit-CSP", StringComparison.OrdinalIgnoreCase);

    private static bool IsOpaqueNestedMessageDiagnostic(EmailDiagnostic diagnostic) =>
        diagnostic.Location?.IndexOf("/message", StringComparison.Ordinal) >= 0;

    private static async Task<OfficeContentSafetyReport> InspectDocumentContentSafetyAsync(
        MhtmlDocument document,
        OfficeContentSafetyOptions options,
        CancellationToken cancellationToken) {
        HtmlRenderOptions renderOptions = CreateContentSafetyRenderOptions(document, options);
        var part = new HtmlContentSafetyPackagePart("root", document.Html, "MHTML/Root", renderOptions);
        return await HtmlContentSafety.InspectPackagePartsAsync(
            "MHTML",
            new[] { part },
            options,
            cancellationToken).ConfigureAwait(false);
    }

    private static HtmlRenderOptions CreateContentSafetyRenderOptions(MhtmlDocument document, OfficeContentSafetyOptions options) {
        var renderOptions = new HtmlRenderOptions {
            MaxInputCharacters = options.MaxCharacters,
            MaxResourceBytes = Math.Min(options.MaxInputBytes, int.MaxValue),
            MaxTotalResourceBytes = options.MaxExpandedPackageBytes,
            MaxResourceCount = options.MaxPackageEntries,
            MaxResourceRequests = options.MaxPackageEntries
        };
        document.ConfigureRenderOptions(renderOptions, MhtmlRemoteResourcePolicy.CreateEmbeddedOnlyProfile());
        return renderOptions;
    }

    private static EmailLoadOptions IntersectReaderOptions(EmailLoadOptions source, OfficeContentSafetyOptions safety) =>
        new EmailLoadOptions {
            MaxInputBytes = Math.Min(source.MaxInputBytes, safety.MaxInputBytes),
            MaxHeaderBytes = source.MaxHeaderBytes,
            MaxHeaderCount = source.MaxHeaderCount,
            MaxPartCount = Math.Min(source.MaxPartCount, safety.MaxPackageEntries),
            MaxMimeDepth = source.MaxMimeDepth,
            MaxAttachmentBytes = Math.Min(source.MaxAttachmentBytes, safety.MaxInputBytes),
            MaxTotalAttachmentBytes = Math.Min(source.MaxTotalAttachmentBytes, safety.MaxExpandedPackageBytes),
            MaxNestedMessageDepth = source.MaxNestedMessageDepth,
            IncludeAttachmentContent = true,
            PreserveRawSource = false,
            MaxCompoundDirectoryEntries = source.MaxCompoundDirectoryEntries,
            MaxMapiPropertyCount = source.MaxMapiPropertyCount,
            MaxDecodedPropertyBytes = Math.Min(source.MaxDecodedPropertyBytes, safety.MaxExpandedPackageBytes),
            MaxTnefAttributeCount = source.MaxTnefAttributeCount,
            MaxAttachmentCount = Math.Min(source.MaxAttachmentCount, safety.MaxPackageEntries),
            IncludeEmbeddedMessages = source.IncludeEmbeddedMessages
        };
}

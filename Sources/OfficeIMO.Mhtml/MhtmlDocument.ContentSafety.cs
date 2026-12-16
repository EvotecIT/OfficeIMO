using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using OfficeIMO.Html;

namespace OfficeIMO.Mhtml;

public sealed partial class MhtmlDocument {
    /// <summary>Inspects concealed machine-readable HTML in a bounded MHTML archive.</summary>
    public static OfficeContentSafetyReport InspectContentSafety(
        byte[] archiveBytes,
        OfficeContentSafetyOptions? options = null,
        EmailLoadOptions? mimeOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(archiveBytes);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        OfficeContentSafetyInputGuard.ValidateBytes(archiveBytes, effective);
        // An archive whose MIME structure cannot be read unambiguously is reported as a damaged MHTML file, whichever check
        // finds it. HTML the inspection cannot model still fails with InvalidDataException, as it does for other formats.
        MhtmlDocument document = OfficeInvalidFile.Read(OfficeLimitOwners.Mhtml,
            () => LoadForContentSafety(archiveBytes, effective, mimeOptions, cancellationToken));
        return InspectDocumentContentSafetyAsync(document, effective, cancellationToken).GetAwaiter().GetResult();
    }

    /// <summary>Inspects concealed machine-readable HTML in a bounded MHTML file.</summary>
    public static OfficeContentSafetyReport InspectContentSafety(
        string filePath,
        OfficeContentSafetyOptions? options = null,
        EmailLoadOptions? mimeOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        return InspectContentSafety(OfficeContentSafetyInputGuard.ReadAllBytes(filePath, effective), effective, mimeOptions, cancellationToken);
    }

    /// <summary>Removes exact selected concealed HTML findings, then reopens and reinspects the MHTML archive.</summary>
    public static OfficeContentCleanupResult RemoveSelectedContent(
        byte[] archiveBytes,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null,
        EmailLoadOptions? mimeOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(archiveBytes);
        ArgumentNullException.ThrowIfNull(selection);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        OfficeContentSafetyInputGuard.ValidateBytes(archiveBytes, options.Inspection);
        MhtmlDocument document = LoadForContentSafety(archiveBytes, options.Inspection, mimeOptions, cancellationToken);
        HtmlRenderOptions renderOptions = CreateContentSafetyRenderOptions(document, options.Inspection);
        var part = new HtmlContentSafetyPackagePart("root", document.Html, "MHTML/Root", renderOptions);
        HtmlContentSafetyPackageCleanupResult cleaned = HtmlContentSafety.RemoveSelectedPackagePartsAsync(
            "MHTML",
            new[] { part },
            selection,
            options.Inspection,
            cancellationToken).GetAwaiter().GetResult();
        if (cleaned.Changes.Count == 0) {
            return new OfficeContentCleanupResult((byte[])archiveBytes.Clone(), cleaned.Before, cleaned.Before, cleaned.Changes);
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
        OfficeContentSafetyReport after = InspectContentSafety(output, options.Inspection, mimeOptions, cancellationToken);
        return new OfficeContentCleanupResult(output, cleaned.Before, after, cleaned.Changes);
    }

    /// <summary>Atomically writes an explicitly cleaned MHTML artifact.</summary>
    public static OfficeContentCleanupResult RemoveSelectedContent(
        string inputPath,
        string outputPath,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null,
        EmailLoadOptions? mimeOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        byte[] input = OfficeContentSafetyInputGuard.ReadAllBytes(inputPath, options.Inspection);
        OfficeContentCleanupResult result = RemoveSelectedContent(input, selection, options, mimeOptions, cancellationToken);
        OfficeFileCommit.WriteAllBytes(outputPath, result.Output);
        return result;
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

using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal;
using OfficeIMO.Email.Store;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Email;

namespace OfficeIMO;

public static partial class OfficeDocument {
    private static void InspectSummary(OfficeDocumentInfo result, Stream source, OfficeInspectOptions settings,
        CancellationToken cancellationToken, bool sourceIsPath = false) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(settings.MaxInputBytes, nameof(settings.MaxInputBytes));
        long maximum = Math.Min(settings.MaxInputBytes, settings.Reader.MaxInputBytes ?? long.MaxValue);
        ReaderOptions readOptions = DocumentReaderEngine.NormalizeOptions(settings.Reader, inheritProjection: false);
        readOptions.MaxInputBytes = maximum;
        var detectionOptions = settings.Detection ?? new ReaderDetectionOptions {
            Mode = readOptions.DetectionMode, MaxProbeBytes = readOptions.DetectionMaxProbeBytes,
            MaxContainerEntries = readOptions.DetectionMaxContainerEntries,
            InspectContainers = readOptions.DetectionInspectContainers
        };
        readOptions.DetectionMode = detectionOptions.Mode;
        readOptions.DetectionMaxProbeBytes = detectionOptions.MaxProbeBytes;
        readOptions.DetectionMaxContainerEntries = detectionOptions.MaxContainerEntries;
        readOptions.DetectionInspectContainers = detectionOptions.InspectContainers;
        byte[] bytes = OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Office, () => OfficeStreamReader.ReadAllBytes(source, cancellationToken, maximum));
        using var input = new MemoryStream(bytes, writable: false);
        OfficeDocumentReader reader = settings.DocumentReader ?? new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers(settings.Formats).Build();
        result.Detection = reader.Detect(input, result.Source, detectionOptions);
        result.Format = result.Detection.Kind;
        bool encryptedPackage = result.Detection.Evidence.Contains("container:ole-encrypted-openxml-package", StringComparer.Ordinal);
        if (encryptedPackage) {
            result.IsEncrypted = true;
            if (string.IsNullOrEmpty(settings.Reader.OpenPassword)) return;
        }
        cancellationToken.ThrowIfCancellationRequested();
        input.Position = 0;
        // A supplied registry owns its custom parsing and format policy. Never bypass it with a built-in loader.
        if (settings.DocumentReader != null) {
            ApplyReadSummary(result, sourceIsPath
                ? reader.ReadDocument(result.Source, readOptions, cancellationToken)
                : reader.ReadDocument(input, result.Source, readOptions, cancellationToken), settings);
            return;
        }
        // The detector can classify macro/template workbook packages as generic ZIP. The registered
        // Excel family still owns their native inspection; its loader enforces the same admission policy.
        ReaderInputKind nativeKind = result.Format;
        if (nativeKind == ReaderInputKind.Zip && result.Detection.ExtensionKind == ReaderInputKind.Excel &&
            OfficeIMO.Excel.ExcelFormatCatalog.TryGetByExtension(result.Source, out _))
            nativeKind = ReaderInputKind.Excel;
        switch (nativeKind) {
            case ReaderInputKind.Word:
                using (var document = OfficeIMO.Reader.Word.WordReaderAdapter.Load(input, readOptions, cancellationToken))
                    PopulateSummary(result, document, settings, cancellationToken);
                break;
            case ReaderInputKind.Excel:
                using (var document = OfficeIMO.Reader.Excel.ExcelReaderAdapter.Load(input, result.Source, readOptions))
                    PopulateSummary(result, document, settings, cancellationToken);
                break;
            case ReaderInputKind.PowerPoint:
                using (var document = OfficeIMO.Reader.PowerPoint.PowerPointReaderAdapter.Load(input, result.Source, readOptions, cancellationToken))
                    PopulateSummary(result, document, settings, cancellationToken);
                break;
            case ReaderInputKind.Pdf:
                PdfLoadOptions pdf = SummaryPdfOptions(settings, maximum);
                PdfDocumentPreflight preflight = PdfDocument.Preflight(bytes, pdf, cancellationToken);
                ApplyPdfSummary(result, preflight, settings);
                if (settings.IncludeContent && preflight.CanReadLogicalObjects) {
                    input.Position = 0;
                    ApplyReadSummary(result, reader.ReadDocument(input, result.Source, readOptions, cancellationToken), settings);
                }
                break;
            case ReaderInputKind.Visio:
                PopulateSummary(result, OfficeIMO.Reader.Visio.VisioReaderAdapter.LoadForInspection(input, result.Source, readOptions, cancellationToken), settings, cancellationToken);
                break;
            case ReaderInputKind.Email when !settings.IncludeContent && !settings.Detailed:
                ApplyReadSummary(result, CreateEmailSummaryReader(settings.Formats.Email)
                    .ReadDocument(input, result.Source, readOptions, cancellationToken), settings);
                break;
            default:
                ApplyReadSummary(result, reader.ReadDocument(input, result.Source, readOptions, cancellationToken), settings);
                break;
        }
        if (!result.IsEncrypted.HasValue && result.Detection.ContentInspected &&
            result.Detection.ContentConfidence >= ReaderDetectionConfidence.Medium &&
            !result.Detection.Evidence.Any(value => value.StartsWith("container:ole", StringComparison.Ordinal)))
            result.IsEncrypted = false;
    }

    // A summary shows nothing of the attachments, so they are neither decoded nor read as documents of their own.
    private static OfficeDocumentReader CreateEmailSummaryReader(ReaderEmailHandlersOptions? options) {
        ReaderEmailOptions artifacts = EmailArtifactReaderAdapter.Clone(options?.Artifacts);
        artifacts.IncludeAttachmentContent = false;
        ReaderEmailStoreOptions stores = ReaderEmailStoreOptionsCloner.CloneOrDefault(options?.Stores);
        EmailStoreItemReadOptions items = stores.ItemReadOptions ?? new EmailStoreItemReadOptions();
        stores.ItemReadOptions = new EmailStoreItemReadOptions {
            Parts = items.Parts & ~EmailStoreItemReadParts.AttachmentContent,
            MaxDecodedPropertyBytes = items.MaxDecodedPropertyBytes,
            PreferStreamingAttachmentContent = items.PreferStreamingAttachmentContent
        };
        return new OfficeDocumentReaderBuilder().AddEmailHandlers(new ReaderEmailHandlersOptions {
            Artifacts = artifacts, Stores = stores, AddressBooks = options?.AddressBooks, Mhtml = options?.Mhtml
        }).Build();
    }

    // The reader's load options are used only when the caller set them; inspection otherwise keeps each check's own
    // limits, which are strict for untrusted input.
    private static PdfLoadOptions? AssignedPdfLoadOptions(OfficeIMO.Reader.Pdf.ReaderPdfOptions? options) =>
        options is { LoadOptionsAssigned: true } ? options.LoadOptions : null;

    private static OfficeContentSafetyReport InspectPdfContentSafety(byte[] bytes, OfficeInspectOptions settings, CancellationToken cancellationToken) {
        OfficeContentSafetyInputGuard.ValidateBytes(bytes, settings.ContentSafety!);
        using PdfDocument pdf = PdfDocument.Load(bytes, AssignedPdfLoadOptions(settings.Formats.Pdf), cancellationToken);
        return pdf.InspectContentSafety(settings.ContentSafety, cancellationToken);
    }

    private static PdfLoadOptions SummaryPdfOptions(OfficeInspectOptions settings, long? maximum = null) =>
        (AssignedPdfLoadOptions(settings.Formats.Pdf) ?? PdfLoadOptions.UntrustedDefaults)
        .Clone(maximum, settings.Reader.OpenPassword);

    private static void ApplyPdfSummary(OfficeDocumentInfo result, PdfDocumentPreflight preflight, OfficeInspectOptions settings) {
        result.Format = ReaderInputKind.Pdf;
        result.PdfPreflight = preflight;
        result.IsEncrypted = preflight.Probe.HasEncryption ? true : preflight.CanRead ? false : null;
        result.PageCount = preflight.DocumentInfo?.PageCount;
        if (settings.Detailed) result.Details = (object?)preflight.DocumentInfo ?? preflight;
    }

    private static void ApplyReadSummary(OfficeDocumentInfo result, OfficeDocumentReadResult document, OfficeInspectOptions settings) {
        result.Format = document.Kind;
        // Page-like containers can represent sheets, slides or a selected subset, not source totals.
        // A normalized projection without qualified source-count evidence leaves totals unknown.
        if (settings.IncludeContent) result.Content = document;
        if (settings.Detailed && result.Details == null) result.Details = document;
    }
}

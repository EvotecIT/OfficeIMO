using OfficeIMO.ContentSafety;
using OfficeIMO.Provenance;
using OfficeIMO.Security;
using OfficeIMO.Word;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Visio;
using OfficeIMO.OpenDocument;
using OfficeIMO.Epub;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

namespace OfficeIMO;

/// <summary>Inspects documents through the native format handlers included by the front-door package.</summary>
public static partial class OfficeDocument {
    /// <summary>Returns bounded content, native inspection metadata and explicit coverage findings without modifying the source.</summary>
#pragma warning disable RS0026 // The path and loaded-document overloads take different required inputs.
    public static OfficeDocumentInfo Inspect(string path, OfficeInspectOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeInspectOptions settings = options ?? new();
        if (settings.Formats == null || ((settings.IncludeContent || settings.IncludeSummary) && settings.Reader == null)) throw new ArgumentException("Reader and format settings are required.", nameof(options));
        string source = Path.GetFullPath(path);
        cancellationToken.ThrowIfCancellationRequested();
        var result = new OfficeDocumentInfo(source);
        string extension = Path.GetExtension(source);
        if (settings.PdfPreflight != null) {
            using var input = File.OpenRead(source);
            byte[] bytes = OfficeIMO.Core.Internal.OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Office,
                () => OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(input, cancellationToken, settings.PdfPreflight.Limits.MaxInputBytes));
            result.PdfPreflight = PdfDocument.Preflight(bytes, settings.PdfPreflight, cancellationToken);
        }
        if (settings.ContentSafety != null) {
            result.ContentSafety = extension.ToLowerInvariant() switch {
                ".docx" or ".docm" or ".dotx" or ".dotm" => WordDocument.InspectContentSafety(source, settings.ContentSafety, cancellationToken),
                ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlsb" or ".xls" or ".xlam" => ExcelDocument.InspectContentSafety(source, settings.ContentSafety),
                ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" => PowerPointDocument.InspectContentSafety(source, settings.ContentSafety),
                ".pdf" => InspectPdfContentSafety(OfficeContentSafetyInputGuard.ReadAllBytes(source, settings.ContentSafety, inspectZipPackage: false, cancellationToken), settings, cancellationToken),
                _ => throw new NotSupportedException("Concealed-content inspection is not supported for this source format.")
            };
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (settings.Provenance != null) {
            OfficeProvenanceOptions provenance = settings.Provenance.Snapshot(cancellationToken);
            result.Provenance = extension.ToLowerInvariant() switch {
                ".docx" or ".docm" or ".dotx" or ".dotm" => WordDocument.InspectProvenance(source, provenance),
                ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlsb" or ".xlam" => ExcelDocument.InspectProvenance(source, provenance),
                ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" => PowerPointDocument.InspectProvenance(source, provenance),
                ".vsdx" or ".vsdm" or ".vstx" or ".vstm" or ".vssx" or ".vssm" => VisioDocument.InspectProvenance(source, provenance),
                ".odt" or ".ods" or ".odp" or ".odg" or ".ott" or ".ots" or ".otp" or ".otg" => OdfDocument.InspectProvenance(source, provenance),
                ".epub" => EpubDocument.InspectProvenance(source, provenance),
                ".pdf" => PdfProvenance.InspectFile(source, provenance, AssignedPdfLoadOptions(settings.Formats.Pdf)),
                _ => throw new NotSupportedException("Provenance inspection is not supported for this source format.")
            };
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (settings.IncludeHiddenData) {
            using var input = File.OpenRead(source);
            result.HiddenData = InspectHiddenData(OfficeIMO.Core.Internal.OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Office,
                () => OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(input, cancellationToken, settings.MaxInputBytes)), source, settings);
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (settings.PackageSignatures != null) result.PackageSignatures = OfficePackageSignatureService.Inspect(source, settings.PackageSignatures);
        if (settings.VbaSignatures != null) result.VbaSignatures = OfficeVbaSignatureService.Inspect(source, settings.VbaSignatures);
        cancellationToken.ThrowIfCancellationRequested();
        if (settings.IncludeSummary) {
            using var input = File.OpenRead(source);
            InspectSummary(result, input, settings, cancellationToken, sourceIsPath: true);
            result.Modified = new DateTimeOffset(File.GetLastWriteTimeUtc(source));
        }
        if (settings.IncludeContent && !settings.IncludeSummary) result.Content = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers(settings.Formats).Build()
            .ReadDocument(source, settings.Reader, cancellationToken);
        return result;
    }

}

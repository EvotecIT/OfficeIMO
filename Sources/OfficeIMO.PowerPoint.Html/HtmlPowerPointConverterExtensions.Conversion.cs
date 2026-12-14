using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Html;

public static partial class HtmlPowerPointConverterExtensions {
    /// <summary>Converts prepared HTML into a native presentation.</summary>
    public static PptCore.PowerPointDocument ToPowerPoint(this HtmlConversionDocument document, HtmlPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPowerPoint(options, out report, cancellationToken));

    /// <summary>Converts prepared HTML into a native presentation and returns the completed conversion report.</summary>
    internal static PptCore.PowerPointDocument ToPowerPoint(this HtmlConversionDocument document, HtmlPowerPointExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlPowerPointExportOptions effective = HtmlPowerPointExportOptions.CreateEffective(options);
        HtmlToPowerPointResult result = document.ConvertToPowerPointWithEvidence(effective);
        PptCore.PowerPointDocument value = GetPresentationOrThrow(result);
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("Html", "PowerPoint", result.Report.NativeDiagnostics);
        return OfficeConversionOutput.Complete(value, source, effective, out report);
    }

    /// <summary>Converts prepared HTML into a native presentation, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<PptCore.PowerPointDocument>> ToPowerPointAsync(this HtmlConversionDocument document, HtmlPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        HtmlPowerPointExportOptions effective = HtmlPowerPointExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this HtmlConversionDocument document, string path, HtmlPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        HtmlPowerPointExportOptions effective = HtmlPowerPointExportOptions.CreateEffective(options);
        using PptCore.PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this HtmlConversionDocument document, Stream stream, HtmlPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlPowerPointExportOptions effective = HtmlPowerPointExportOptions.CreateEffective(options);
        using PptCore.PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this HtmlConversionDocument document, string path, HtmlPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        HtmlPowerPointExportOptions effective = HtmlPowerPointExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using PptCore.PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref converted, effective, save => value.EncodeForPath(path, save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this HtmlConversionDocument document, Stream stream, HtmlPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlPowerPointExportOptions effective = HtmlPowerPointExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using PptCore.PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref converted, effective, save => value.ToBytes(save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}

using OfficeIMO.Core.Internal;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOpenDocumentConversionExtensions {
    /// <summary>Converts a presentation to an in-memory ODP presentation; the LossPolicy option rejects loss.</summary>
    public static OdpPresentation ToOpenDocument(this PowerPointDocument source, PowerPointOpenDocumentConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOpenDocument(options, out report, cancellationToken));

    /// <summary>Converts a presentation to an in-memory ODP presentation; the LossPolicy option rejects loss and returns the completed conversion report.</summary>
    internal static OdpPresentation ToOpenDocument(this PowerPointDocument source, PowerPointOpenDocumentConversionOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<OdpPresentation> result = source.ConvertToOpenDocumentWithEvidence(options);
        OdpPresentation value = result.Value;
        OfficeConversionReport evidence = result.Report;
        return OfficeConversionOutput.Complete(value, evidence, false, out report);
    }

    /// <summary>Converts a presentation to an in-memory ODP presentation; the LossPolicy option rejects loss, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<OdpPresentation>> ToOpenDocumentAsync(this PowerPointDocument source, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (source.ToOpenDocument(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsOpenDocument(this PowerPointDocument source, string path, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        using OdpPresentation value = source.ToOpenDocument(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsOpenDocument(this PowerPointDocument source, Stream stream, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        using OdpPresentation value = source.ToOpenDocument(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOpenDocumentAsync(this PowerPointDocument source, string path, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using OdpPresentation value = source.ToOpenDocument(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOpenDocumentAsync(this PowerPointDocument source, Stream stream, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using OdpPresentation value = source.ToOpenDocument(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new OdfSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts an ODP presentation to an in-memory presentation; the LossPolicy option rejects loss.</summary>
    public static PowerPointDocument ToPowerPoint(this OdpPresentation source, PowerPointOpenDocumentConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToPowerPoint(options, out report, cancellationToken));

    /// <summary>Converts an ODP presentation to an in-memory presentation; the LossPolicy option rejects loss and returns the completed conversion report.</summary>
    internal static PowerPointDocument ToPowerPoint(this OdpPresentation source, PowerPointOpenDocumentConversionOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<PowerPointDocument> result = source.ConvertToPowerPointWithEvidence(options);
        PowerPointDocument value = result.Value;
        OfficeConversionReport evidence = result.Report;
        return OfficeConversionOutput.Complete(value, evidence, false, out report);
    }

    /// <summary>Converts an ODP presentation to an in-memory presentation; the LossPolicy option rejects loss, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<PowerPointDocument>> ToPowerPointAsync(this OdpPresentation source, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (source.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this OdpPresentation source, string path, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        using PowerPointDocument value = source.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.EncodeForPath(path, new PowerPointSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this OdpPresentation source, Stream stream, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        using PowerPointDocument value = source.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new PowerPointSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this OdpPresentation source, string path, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using PowerPointDocument value = source.ToPowerPoint(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.EncodeForPath(path, new PowerPointSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this OdpPresentation source, Stream stream, PowerPointOpenDocumentConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointOpenDocumentConversionOptions effective = PowerPointOpenDocumentConversionOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using PowerPointDocument value = source.ToPowerPoint(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new PowerPointSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}

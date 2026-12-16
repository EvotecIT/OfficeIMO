using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Rtf.Pdf;

/// <content>Converts the first-party logical PDF model to editable RTF with loss evidence.</content>
public static partial class RtfPdfConverterExtensions {
    /// <summary>Reconstructs editable RTF from the supported PDF semantics.</summary>
    public static RtfDocument ToRtf(this PdfCore.PdfDocument document, PdfRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToRtf(options, out report, cancellationToken));

    /// <summary>Reconstructs RTF and retains completed semantic reconstruction diagnostics.</summary>
    internal static RtfDocument ToRtf(this PdfCore.PdfDocument document, PdfRtfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);
        return document.Read(cancellationToken: cancellationToken).ToRtf(options, out report, cancellationToken);
    }

    /// <summary>Reconstructs RTF asynchronously and returns the document with its report.</summary>
    public static Task<OfficeConversionResult<RtfDocument>> ToRtfAsync(this PdfCore.PdfDocument document,
        PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeConversionOutput.RunAsync(() => (document.ToRtf(options, out OfficeConversionReport report, cancellationToken), report), cancellationToken);

    /// <summary>Writes reconstructed RTF and returns its completed conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this PdfCore.PdfDocument document,
        string path, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        OfficeConversionFailures.Run(report, () => OfficeFileCommit.WriteAllBytes(fullPath, bytes, conflict));
        return OfficeConversionOutput.WithPath(report, fullPath);
    }

    /// <summary>Writes reconstructed RTF and returns its completed conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this PdfCore.PdfDocument document,
        Stream stream, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        OfficeConversionFailures.Run(report, () => OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken));
        return report;
    }

    /// <summary>Asynchronously writes reconstructed RTF and returns its completed conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this PdfCore.PdfDocument document,
        string path, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes, conflict, cancellationToken)).ConfigureAwait(false);
        return OfficeConversionOutput.WithPath(report, fullPath);
    }

    /// <summary>Asynchronously writes reconstructed RTF and returns its completed conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this PdfCore.PdfDocument document,
        Stream stream, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken)).ConfigureAwait(false);
        return report;
    }

    /// <summary>Reconstructs editable RTF from the supported PDF semantics.</summary>
    internal static RtfDocument ToRtf(this PdfCore.PdfDocumentReadResult document, PdfRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToRtf(options, out report, cancellationToken));

    /// <summary>Reconstructs RTF and retains completed semantic reconstruction diagnostics.</summary>
    internal static RtfDocument ToRtf(this PdfCore.PdfDocumentReadResult document, PdfRtfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);
        PdfRtfExportOptions operation = PdfRtfExportOptions.CreateEffective(options);
        operation.CancellationToken = cancellationToken;
        RtfDocument value = PdfRtfConverter.Convert(document, operation);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Complete(value, new PdfRtfConversionReport(operation.Report), operation.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Reconstructs RTF asynchronously and returns the document with its report.</summary>
    internal static Task<OfficeConversionResult<RtfDocument>> ToRtfAsync(this PdfCore.PdfDocumentReadResult document,
        PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeConversionOutput.RunAsync(() => (document.ToRtf(options, out OfficeConversionReport report, cancellationToken), report), cancellationToken);

    /// <summary>Writes reconstructed RTF and returns its completed conversion report.</summary>
    internal static OfficeConversionReport SaveAsRtf(this PdfCore.PdfDocumentReadResult document,
        string path, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        OfficeConversionFailures.Run(report, () => OfficeFileCommit.WriteAllBytes(fullPath, bytes, conflict));
        return OfficeConversionOutput.WithPath(report, fullPath);
    }

    /// <summary>Writes reconstructed RTF and returns its completed conversion report.</summary>
    internal static OfficeConversionReport SaveAsRtf(this PdfCore.PdfDocumentReadResult document,
        Stream stream, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        OfficeConversionFailures.Run(report, () => OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken));
        return report;
    }

    /// <summary>Asynchronously writes reconstructed RTF and returns its completed conversion report.</summary>
    internal static async Task<OfficeConversionReport> SaveAsRtfAsync(this PdfCore.PdfDocumentReadResult document,
        string path, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes, conflict, cancellationToken)).ConfigureAwait(false);
        return OfficeConversionOutput.WithPath(report, fullPath);
    }

    /// <summary>Asynchronously writes reconstructed RTF and returns its completed conversion report.</summary>
    internal static async Task<OfficeConversionReport> SaveAsRtfAsync(this PdfCore.PdfDocumentReadResult document,
        Stream stream, PdfRtfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfRtfExportOptions effective = PdfRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = SerializeRtf(value, effective, ref report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken)).ConfigureAwait(false);
        return report;
    }

    // The written RTF is the call's output, so MaxOutputBytes bounds it.
    private static byte[] SerializeRtf(RtfDocument value, PdfRtfExportOptions options, ref OfficeConversionReport report, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Encode<RtfSaveOptions>(ref report, options, save => value.ToBytes(save, cancellationToken));
    }
}

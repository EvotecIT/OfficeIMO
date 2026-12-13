using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Rdl;

/// <summary>Saves report layouts as RDL for editing in other report tools.</summary>
public static class RdlExportExtensions {
    /// <summary>Saves the report layout as RDL.</summary>
    /// <param name="report">The loaded report. Crystal reports are translated to RDL 2016.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and everything the RDL could not keep.</returns>
    /// <remarks>
    /// The file holds the layout, not the rows: data connections and saved rows are left out, and the application that opens
    /// it supplies the data. The translated layout can use more RDL features than <see cref="RdlReport.Load(string, RdlReportLoadOptions?, CancellationToken)"/> reads back.
    /// </remarks>
    public static OfficeConversionReport SaveAsRdl(this ReportDocument report, string path, RdlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        var (bytes, conversion, effective) = Build(report, destination, options, cancellationToken);
        return Complete(conversion.WithOutputPath(OfficeImageExportPath.CommitAllBytes(destination, bytes, effective.FileConflict)), bytes, effective);
    }

    /// <summary>Writes the report layout as RDL to a stream and leaves the stream open.</summary>
    public static OfficeConversionReport SaveAsRdl(this ReportDocument report, Stream destination, RdlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        var (bytes, conversion, effective) = Build(report, null, options, cancellationToken);
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, bytes, cancellationToken);
        return Complete(conversion, bytes, effective);
    }

    /// <summary>Asynchronously saves the report layout as RDL.</summary>
    public static async Task<OfficeConversionReport> SaveAsRdlAsync(this ReportDocument report, string path, RdlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        var (bytes, conversion, effective) = await Task.Run(() => Build(report, destination, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        string written = await OfficeImageExportPath.CommitAllBytesAsync(destination, bytes, effective.FileConflict, cancellationToken).ConfigureAwait(false);
        return Complete(conversion.WithOutputPath(written), bytes, effective);
    }

    /// <summary>Asynchronously writes the report layout as RDL to a stream and leaves the stream open.</summary>
    public static async Task<OfficeConversionReport> SaveAsRdlAsync(this ReportDocument report, Stream destination, RdlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        var (bytes, conversion, effective) = await Task.Run(() => Build(report, null, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        await OfficeStreamWriter.WriteAllBytesAsync(destination, bytes, cancellationToken).ConfigureAwait(false);
        return Complete(conversion, bytes, effective);
    }

    private static (byte[] Bytes, OfficeConversionReport Report, RdlExportOptions Options) Build(ReportDocument report,
        string? path, RdlExportOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        var effective = RdlExportOptions.CreateEffective(options);
        effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, 0));
        var (bytes, conversion) = effective.Package
            ? RdlReport.BuildPackageArchive(report, OfficeLossPolicy.Report, token)
            : RdlWriter.Build(report, OfficeLossPolicy.Report, token);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) conversion.ThrowIfLoss();
        OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.LongLength, effective);
        effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Saving, 0, 1, destinationPath: path));
        token.ThrowIfCancellationRequested();
        return (bytes, conversion, effective);
    }

    private static OfficeConversionReport Complete(OfficeConversionReport report, byte[] bytes, RdlExportOptions options) {
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: report.OutputPath,
            completedBytes: bytes.LongLength));
        return report;
    }
}

using OfficeIMO.PowerPoint;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markup.PowerPoint;

/// <summary>Converts typed OfficeIMO Markup into editable PowerPoint documents.</summary>
public static class OfficeMarkupPowerPointConverterExtensions {
    /// <summary>Converts markup into a detached document owned by the caller.</summary>
    public static PowerPointDocument ToPowerPoint(this OfficeMarkupDocument document, MarkupPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPowerPoint(options, out report, cancellationToken));

    /// <summary>Converts markup and retains mapping and native validation evidence.</summary>
    internal static PowerPointDocument ToPowerPoint(this OfficeMarkupDocument document, MarkupPowerPointExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        MarkupPowerPointExportOptions resolved = MarkupPowerPointExportOptions.CreateEffective(options);
        IReadOnlyList<OfficeMarkupDiagnostic> diagnostics = CollectDiagnostics(document, resolved);
        var result = new OfficeMarkupPowerPointExporter().Build(document, resolved, diagnostics);
        report = result.Report;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (!result.Succeeded) throw new OfficeConversionException("Markup conversion failed validation.", report);
            if (resolved.LossPolicy == OfficeLossPolicy.Fail && report.HasLoss) throw new OfficeConversionException("Markup conversion reported fidelity loss.", report);
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Converts markup on the thread pool and returns the document with its completed report.</summary>
    public static Task<OfficeConversionResult<PowerPointDocument>> ToPowerPointAsync(this OfficeMarkupDocument document,
        MarkupPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkupPowerPointExportOptions effective = MarkupPowerPointExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted presentation to a path and returns its report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this OfficeMarkupDocument document, string path, MarkupPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        MarkupPowerPointExportOptions effective = MarkupPowerPointExportOptions.CreateEffective(options);
        var (bytes, report) = Encode(document, path, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted presentation to a caller-owned stream and returns its report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this OfficeMarkupDocument document, Stream stream, MarkupPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkupPowerPointExportOptions effective = MarkupPowerPointExportOptions.CreateEffective(options);
        var (bytes, report) = Encode(document, null, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted presentation to a path and returns its report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this OfficeMarkupDocument document, string path,
        MarkupPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        MarkupPowerPointExportOptions effective = MarkupPowerPointExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => Encode(document, path, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted presentation to a caller-owned stream and returns its report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this OfficeMarkupDocument document, Stream stream,
        MarkupPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkupPowerPointExportOptions effective = MarkupPowerPointExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => Encode(document, null, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    // A path selects the presentation type by its extension, as a PowerPoint save does; a stream receives a PPTX.
    private static (byte[] Bytes, OfficeConversionReport Report) Encode(OfficeMarkupDocument document, string? path,
        MarkupPowerPointExportOptions effective, CancellationToken cancellationToken) {
        using PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return (OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => path == null ? value.ToBytes(save) : value.EncodeForPath(path, save)), report);
    }

    private static IReadOnlyList<OfficeMarkupDiagnostic> CollectDiagnostics(
        OfficeMarkupDocument document,
        MarkupPowerPointExportOptions options) {
        var diagnostics = new List<OfficeMarkupDiagnostic>(OfficeMarkupValidator.Validate(document));
        foreach (OfficeMarkupBlock block in document.DescendantsAndSelf()) {
            if (block is OfficeMarkupRawMarkdownBlock) {
                diagnostics.Add(options.IncludeUnsupportedBlocksAsText
                    ? new OfficeMarkupDiagnostic(OfficeDiagnosticSeverity.Warning,
                        "Markdown without a PowerPoint equivalent is represented as its source text.", block, OfficeConversionLossKind.Approximation)
                    : Omitted(block));
            } else if (block is OfficeMarkupExtensionBlock) {
                diagnostics.Add(new OfficeMarkupDiagnostic(
                    OfficeDiagnosticSeverity.Warning,
                    options.IncludeUnsupportedBlocksAsText
                        ? "Extension markup is represented as plain text in PowerPoint output."
                        : "Extension markup is omitted from PowerPoint output.",
                    block,
                    options.IncludeUnsupportedBlocksAsText
                        ? OfficeConversionLossKind.Approximation
                        : OfficeConversionLossKind.Omission));
            }
        }

        return diagnostics.AsReadOnly();
    }

    private static OfficeMarkupDiagnostic Omitted(OfficeMarkupBlock block) => new OfficeMarkupDiagnostic(
        OfficeDiagnosticSeverity.Warning,
        $"{block.Kind} markup is omitted from PowerPoint output.",
        block,
        OfficeConversionLossKind.Omission);
}

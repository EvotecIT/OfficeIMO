#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Workflows;

/// <summary>Projects Markdown outlines to native presentations through the existing Markup conversion engine.</summary>
public static class MarkdownPowerPointConverterExtensions {
    /// <summary>Converts an outline to a detached native presentation.</summary>
    public static PowerPointDocument ToPowerPoint(this MarkdownDocument document, MarkdownPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPowerPoint(options, out report, cancellationToken));

    /// <summary>Converts an outline and returns its complete projection and native renderer findings.</summary>
    internal static PowerPointDocument ToPowerPoint(this MarkdownDocument document, MarkdownPowerPointExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        OfficeConversionResult<PowerPointDocument> converted = document.ToPowerPointAsync(options, cancellationToken).GetAwaiter().GetResult();
        report = converted.Report;
        return converted.Value;
    }

    /// <summary>Converts an outline, asynchronously capturing permitted images before native presentation rendering.</summary>
    public static async Task<OfficeConversionResult<PowerPointDocument>> ToPowerPointAsync(this MarkdownDocument document,
        MarkdownPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        MarkdownPowerPointExportOptions settings = MarkdownPowerPointExportOptions.CreateEffective(options);
        var findings = new List<OfficeDiagnostic>();
        // A presentation cannot store control characters; the text around them is kept.
        string text = document.ToMarkdown(cancellationToken: cancellationToken);
        string storable = OfficeXmlCharacters.Replace(text);
        if (!ReferenceEquals(storable, text)) {
            MarkdownLoadOptions reading = settings.ReaderOptions.Clone();
            reading.FrontMatter = document.Blocks.Any(block => block is FrontMatterBlock);
            document = MarkdownDocument.Parse(storable, reading, cancellationToken);
            findings.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.SimplifiedBlock, OfficeDiagnosticSeverity.Warning,
                "Control characters that a presentation cannot store are shown as replacement characters.",
                "control-characters", "Markdown", OfficeConversionLossKind.Approximation));
        }
        OfficeMarkupDocument markup = MarkdownPowerPointProjection.Build(document, settings, findings, cancellationToken);
        if (findings.Any(finding => finding.Severity == OfficeDiagnosticSeverity.Error))
            throw new OfficeConversionException("The Markdown outline contains invalid presentation markup.",
                new OfficeConversionReport("Markdown", "PowerPoint", diagnostics: findings));
        string root = OfficeTemporaryDirectory.Create("officeimo-markdown-deck-");
        try {
            await MarkdownPowerPointProjection.PrepareImagesAsync(markup.BlockList, settings, root, new Dictionary<string, string>(), findings,
                cancellationToken).ConfigureAwait(false);
            var projection = new OfficeConversionReport("Markdown", "PowerPoint", diagnostics: findings);
            if (settings.LossPolicy == OfficeLossPolicy.Fail) projection.ThrowIfLoss();
            OfficeConversionResult<PowerPointDocument> converted;
            var export = MarkdownPowerPointProjection.ExportOptions(settings, root);
            export.Theme = settings.Theme;
            try { converted = await markup.ToPowerPointAsync(export, cancellationToken).ConfigureAwait(false); }
            catch (OfficeConversionException error) {
                throw new OfficeConversionException(error.Message, new OfficeConversionReport("Markdown", "PowerPoint",
                    diagnostics: OfficeConversionFidelityDiagnostics.Flatten(new[] { projection, error.Report })), OfficeConversionFailures.Cause(error));
            }
            var report = new OfficeConversionReport("Markdown", "PowerPoint", itemsWritten: converted.Value.Slides.Count,
                diagnostics: OfficeConversionFidelityDiagnostics.Flatten(new[] { projection, converted.Report }));
            try { cancellationToken.ThrowIfCancellationRequested(); if (settings.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss(); }
            catch { converted.Value.Dispose(); throw; }
            return new OfficeConversionResult<PowerPointDocument>(converted.Value, report);
        } finally { Directory.Delete(root, recursive: true); }
    }

    /// <summary>Converts an outline and saves the presentation. <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing file.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this MarkdownDocument document, string path,
        MarkdownPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        MarkdownPowerPointExportOptions effective = MarkdownPowerPointExportOptions.CreateEffective(options);
        using PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Converts an outline and writes native presentation bytes to a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this MarkdownDocument document, Stream stream,
        MarkdownPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        MarkdownPowerPointExportOptions effective = MarkdownPowerPointExportOptions.CreateEffective(options);
        using PowerPointDocument value = document.ToPowerPoint(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Converts an outline and saves the presentation. <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing file.</summary>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this MarkdownDocument document, string path,
        MarkdownPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        MarkdownPowerPointExportOptions effective = MarkdownPowerPointExportOptions.CreateEffective(options);
        var converted = await document.ToPowerPointAsync(effective, cancellationToken).ConfigureAwait(false);
        using PowerPointDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts an outline and writes native presentation bytes, leaving the caller stream open.</summary>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this MarkdownDocument document, Stream stream,
        MarkdownPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        MarkdownPowerPointExportOptions effective = MarkdownPowerPointExportOptions.CreateEffective(options);
        var converted = await document.ToPowerPointAsync(effective, cancellationToken).ConfigureAwait(false);
        using PowerPointDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<PowerPointSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}

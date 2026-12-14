using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal;

/// <summary>Hands the combined findings of rendered images to the caller's <c>OnReport</c> callback.</summary>
internal static class OfficeImageReportDelivery {
    internal static OfficeImageExportResult Image(OfficeImageExportOptions? options, string source, Func<OfficeImageExportResult> export) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var timer = Stopwatch.StartNew();
            OfficeImageExportResult image = export();
            report = OfficeImageExportEvidence.CreateReport(source, image, timer.Elapsed);
            return image;
        });

    internal static IReadOnlyList<OfficeImageExportResult> Images(OfficeImageExportOptions? options, string source,
        Func<IReadOnlyList<OfficeImageExportResult>> export) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var findings = new Findings(options, source);
            IReadOnlyList<OfficeImageExportResult> images = export();
            foreach (OfficeImageExportResult image in images) findings.Add(image);
            report = findings.Complete();
            return images;
        });

    /// <summary>For exports that pass each image to a consumer. The report follows the last image.</summary>
    internal static void Images(OfficeImageExportOptions? options, string source, OfficeImageExportConsumer consumer,
        Action<OfficeImageExportConsumer> export) {
        if (options?.OnReport == null || consumer == null) {
            export(consumer!);
            return;
        }
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var findings = new Findings(options, source);
            export(image => {
                findings.Add(image);
                consumer(image);
            });
            report = findings.Complete();
            return true;
        });
    }

    internal static Task<OfficeImageExportResult> ImageAsync(OfficeImageExportOptions? options, string source,
        Func<Task<OfficeImageExportResult>> export) =>
        options?.OnReport is { } onReport
            ? OfficeReportDelivery.LoadAsync(onReport, export, (image, elapsed) => OfficeImageExportEvidence.CreateReport(source, image, elapsed), _ => { })
            : export();

    internal static Task<IReadOnlyList<OfficeImageExportResult>> ImagesAsync(OfficeImageExportOptions? options, string source,
        Func<Task<IReadOnlyList<OfficeImageExportResult>>> export) {
        if (options?.OnReport is not { } onReport) return export();
        var findings = new Findings(options, source);
        return OfficeReportDelivery.LoadAsync(onReport, export, (images, _) => {
            foreach (OfficeImageExportResult image in images) findings.Add(image);
            return findings.Complete();
        }, _ => { });
    }

    /// <inheritdoc cref="Images(OfficeImageExportOptions?, string, OfficeImageExportConsumer, Action{OfficeImageExportConsumer})"/>
    internal static Task ImagesAsync(OfficeImageExportOptions? options, string source, OfficeImageExportAsyncConsumer consumer,
        Func<OfficeImageExportAsyncConsumer, Task> export) {
        if (options?.OnReport is not { } onReport || consumer == null) return export(consumer!);
        var findings = new Findings(options, source);
        return OfficeReportDelivery.LoadAsync(onReport, async () => {
            await export((image, token) => {
                findings.Add(image);
                return consumer(image, token);
            }).ConfigureAwait(false);
            return true;
        }, (_, _) => findings.Complete(), _ => { });
    }

    private sealed class Findings {
        private readonly Stopwatch _timer = Stopwatch.StartNew();
        private readonly List<OfficeImageExportDiagnostic> _diagnostics = new();
        private readonly OfficeImageExportFormat _format;
        private readonly string _source;
        private int _count;

        internal Findings(OfficeImageExportOptions? options, string source) {
            _format = (options ?? new OfficeImageExportOptions()).Format;
            _source = source;
        }

        internal void Add(OfficeImageExportResult image) {
            _count++;
            _diagnostics.AddRange(image.Diagnostics);
        }

        internal OfficeConversionReport Complete() =>
            OfficeImageExportEvidence.CreateReport(_source, _format, _diagnostics, _count, _timer.Elapsed);
    }
}

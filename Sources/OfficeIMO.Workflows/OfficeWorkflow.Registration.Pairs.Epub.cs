using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Mobi;
using OfficeIMO.Provenance;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    internal static bool IsPublicationEpubRoute(string? routeId) =>
        routeId is "docx-epub" or "markdown-epub" or "html-epub" or "txt-epub" or "rtf-epub" or "odt-epub" or "pdf-epub" or "web-articles-epub";

    internal static void ValidateAzw3Artifact(Stream output, string name, long maximumOutputBytes, CancellationToken token) =>
        _ = ImportMobi(output, name, maximumOutputBytes, token);

    internal static async Task ValidateManuscriptArtifactAsync(Stream output, long maximumOutputBytes,
        EpubPublicationLoadOptions? retentionLimits, CancellationToken token) {
        EpubPublicationLoadOptions limits = retentionLimits ?? new EpubPublicationLoadOptions();
        var reading = new EpubLoadOptions {
            MaxInputBytes = maximumOutputBytes,
            MaxArchiveEntries = limits.MaxEntries,
            MaxPackageMetadataBytes = Math.Max(limits.MaxMetadataBytes, limits.MaxEntryBytes),
            MaxChapters = limits.MaxEntries,
            MaxChapterBytes = limits.MaxEntryBytes,
            MaxTotalTextCharacters = limits.MaxExpandedBytes,
            MaxTotalUncompressedBytes = limits.MaxExpandedBytes,
            FallbackToHtmlScan = false
        };
        EpubDocument publication = await EpubDocument.LoadAsync(output, reading, token).ConfigureAwait(false);
        if (publication.Chapters.Count == 0 || !publication.ReadSummary.IsComplete ||
            publication.Diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error))
            throw new InvalidDataException("The converted EPUB could not be reopened with readable chapters.");
    }

    private sealed partial class PairRoute {
        private static async Task<OfficeConversionReport> ConvertManuscriptAsync(Stream input, Stream output,
            OfficeConversionOptions conversion, OfficeWorkflowRouteOptions settings, CancellationToken token) {
            EpubManuscriptOptions options = settings.EpubManuscript ?? new EpubManuscriptOptions();
            string sourceName = conversion.SourceName!;
            EpubManuscriptResult imported = await ImportManuscriptAsync(input, conversion, options, settings, token).ConfigureAwait(false);
            if (!imported.Succeeded || conversion.LossPolicy == OfficeLossPolicy.Fail) imported.Report.ThrowIfLoss();

            EpubSaveReport write;
            try {
                var save = new EpubSaveOptions {
                    MaxOutputBytes = conversion.MaxOutputBytes,
                    MaxExpandedBytes = options.RetentionLimits.MaxExpandedBytes,
                    MaxEntries = options.RetentionLimits.MaxEntries
                };
                write = imported.Publication.WriteStaged(output, save, token);
            } catch (Exception error) when (error is (InvalidDataException or OfficeLimitExceededException or NotSupportedException or System.Xml.XmlException)
                && !OfficeIMO.Core.Internal.OfficeOutputLimit.Is(error)) {
                var diagnostic = new OfficeDiagnostic("EPUB_IMPORT_PACKAGE_INVALID", OfficeDiagnosticSeverity.Error, error.Message,
                    sourceName, "OfficeIMO.Epub", OfficeConversionLossKind.Failure);
                var report = new OfficeConversionReport(sourceName, conversion.TargetName!,
                    diagnostics: imported.Report.Diagnostics.Concat(new[] { diagnostic }));
                throw new OfficeConversionException(error.Message, report, error);
            }
            return new OfficeConversionReport(sourceName, conversion.TargetName!, itemsWritten: 1,
                diagnostics: imported.Report.Diagnostics.Concat(write.Diagnostics));
        }

        private static OfficeConversionReport ConvertAzw3(Stream source, Stream destination, OfficeConversionOptions options,
            CancellationToken token, long? stagedInputLimit = null) {
            try {
                OfficeConversionReport report = OfficeInvalidFile.Convert(OfficeLimitOwners.Epub, () =>
                    MobiWriter.WriteAzw3(source, destination, stagedInputLimit ?? options.MaxInputBytes,
                        new EpubAzw3ExportOptions { MaxOutputBytes = options.MaxOutputBytes, LossPolicy = options.LossPolicy }, token));
                return new OfficeConversionReport(options.SourceName!, options.TargetName!, itemsWritten: report.ItemsWritten,
                    diagnostics: report.Diagnostics);
            } catch (OfficeConversionException error) {
                var report = new OfficeConversionReport(options.SourceName!, options.TargetName!, diagnostics: error.Report.Diagnostics);
                throw new OfficeConversionException(error.Message, report, OfficeConversionFailures.Cause(error));
            }
        }

        private static async Task<OfficeConversionReport> ConvertManuscriptAzw3Async(Stream input, Stream output,
            OfficeConversionOptions conversion, OfficeWorkflowRouteOptions settings, CancellationToken token) {
            EpubManuscriptOptions options = settings.EpubManuscript ?? new EpubManuscriptOptions();
            EpubManuscriptResult imported = await ImportManuscriptAsync(input, conversion, options, settings, token,
                includeWordShellStyles: false).ConfigureAwait(false);
            if (!imported.Succeeded || conversion.LossPolicy == OfficeLossPolicy.Fail) imported.Report.ThrowIfLoss();
            using var package = new OfficeBoundedMemoryStream(MobiDocument.MaxInputBytes);
            var save = new EpubSaveOptions {
                MaxOutputBytes = MobiDocument.MaxInputBytes,
                MaxExpandedBytes = options.RetentionLimits.MaxExpandedBytes,
                MaxEntries = options.RetentionLimits.MaxEntries
            };
            EpubSaveReport written = imported.Publication.WriteStaged(package, save, token);
            package.Position = 0;
            var stage = new OfficeConversionReport(conversion.SourceName!, "EPUB",
                diagnostics: imported.Report.Diagnostics.Concat(written.Diagnostics));
            return await RetainSourceAsync(stage, () => Task.FromResult(
                ConvertAzw3(package, output, conversion, token, MobiDocument.MaxInputBytes)), conversion.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
        }

        private static Task<EpubManuscriptResult> ImportManuscriptAsync(Stream input, OfficeConversionOptions conversion,
            EpubManuscriptOptions options, OfficeWorkflowRouteOptions settings, CancellationToken token, bool includeWordShellStyles = true) {
            string sourceName = conversion.SourceName!;
            HtmlLoadOptions? htmlOptions = conversion.HtmlLoad?.Clone();
            if (conversion.ResourceDirectory != null) {
                string sourcePath = conversion.ResourceSourcePath ?? Path.Combine(conversion.ResourceDirectory, Path.GetFileName(sourceName));
                bool defaultPolicy = htmlOptions == null;
                htmlOptions ??= new HtmlLoadOptions();
                htmlOptions.BaseUri ??= new Uri(Path.GetFullPath(sourcePath));
                if (defaultPolicy) htmlOptions.ResourceUrlPolicy = OfficeHtmlResourceResolver.CreateResourcePolicy();
                if (conversion.ResourceSnapshots != null || options.ResourceResolver == null)
                    options.ResourceResolver = OfficeHtmlResourceResolver.CreateResolver(sourcePath, options.MaxResourceBytes, conversion.ResourceSnapshots);
            }
            return BookManuscriptImporter.ImportStreamAsync(input, Path.GetExtension(sourceName), options,
                htmlOptions, Path.GetFileNameWithoutExtension(sourceName), forWrite: true, token,
                maximumXmlCharactersInPart: conversion.MaxXmlCharactersInPart,
                routeSettings: settings, sourcePassword: conversion.SourcePassword, includeWordShellStyles: includeWordShellStyles);
        }
    }
}

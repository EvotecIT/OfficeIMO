using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Chm;

/// <summary>Creates reflowable EPUB publications using the shared manuscript importer and archive-only resources.</summary>
public static class ChmEpubConverterExtensions {
    /// <summary>Imports a linked topic book and its embedded resources into an editable EPUB publication.</summary>
    /// <remarks>Topics resolve through the asynchronous archive resolver; the synchronous form waits for it on the thread pool.</remarks>
    public static EpubPublication ToEpub(this ChmDocument document, ChmEpubExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToEpub(options, out report, cancellationToken));

    /// <summary>Imports a linked topic book into an EPUB publication and returns the source and import findings.</summary>
    internal static EpubPublication ToEpub(this ChmDocument document, ChmEpubExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ChmEpubExportOptions effective = ChmEpubExportOptions.CreateEffective(options);
        EpubManuscriptResult result = Task.Run(() => document.ConvertToEpubWithEvidenceAsync(effective, cancellationToken),
            cancellationToken).GetAwaiter().GetResult();
        return OfficeConversionOutput.Complete(RequireImportedPublication(result), result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Asynchronously imports a linked topic book. Resource resolution never contacts the network or opens external files.</summary>
    public static async Task<OfficeConversionResult<EpubPublication>> ToEpubAsync(this ChmDocument document,
        ChmEpubExportOptions? options = null, CancellationToken cancellationToken = default) {
        ChmEpubExportOptions effective = ChmEpubExportOptions.CreateEffective(options);
        EpubManuscriptResult result = await document.ConvertToEpubWithEvidenceAsync(effective, cancellationToken).ConfigureAwait(false);
        EpubPublication value = OfficeConversionOutput.Complete(RequireImportedPublication(result), result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out OfficeConversionReport report);
        return new OfficeConversionResult<EpubPublication>(value, report);
    }

    /// <summary>Writes the converted EPUB package to a path and returns the import and package-write report.</summary>
    public static OfficeConversionReport SaveAsEpub(this ChmDocument document, string path, ChmEpubExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ChmEpubExportOptions effective = ChmEpubExportOptions.CreateEffective(options);
        EpubSaveOptions.ValidateReaderOutputPath(path, effective.Output.ReaderProfile, effective.Output.GrayscaleImages);
        var (bytes, report) = document.WriteEpub(effective, cancellationToken);
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted EPUB package to a caller-owned stream and returns the import and package-write report.</summary>
    public static OfficeConversionReport SaveAsEpub(this ChmDocument document, Stream stream, ChmEpubExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ChmEpubExportOptions effective = ChmEpubExportOptions.CreateEffective(options);
        var (bytes, report) = document.WriteEpub(effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted EPUB package to a path.</summary>
    public static async Task<OfficeConversionReport> SaveAsEpubAsync(this ChmDocument document, string path,
        ChmEpubExportOptions? options = null, CancellationToken cancellationToken = default) {
        ChmEpubExportOptions effective = ChmEpubExportOptions.CreateEffective(options);
        EpubSaveOptions.ValidateReaderOutputPath(path, effective.Output.ReaderProfile, effective.Output.GrayscaleImages);
        var (bytes, report) = await document.WriteEpubAsync(effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted EPUB package to a caller-owned stream.</summary>
    public static async Task<OfficeConversionReport> SaveAsEpubAsync(this ChmDocument document, Stream stream,
        ChmEpubExportOptions? options = null, CancellationToken cancellationToken = default) {
        ChmEpubExportOptions effective = ChmEpubExportOptions.CreateEffective(options);
        var (bytes, report) = await document.WriteEpubAsync(effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    internal static EpubManuscriptResult ConvertToEpubWithEvidence(this ChmDocument document, ChmConversionOptions? options = null,
        EpubManuscriptOptions? epubOptions = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => document.ConvertToEpubWithEvidenceAsync(Combine(options, epubOptions, null), cancellationToken), cancellationToken).GetAwaiter().GetResult();

    internal static Task<EpubManuscriptResult> ConvertToEpubWithEvidenceAsync(this ChmDocument document, ChmConversionOptions? options = null,
        EpubManuscriptOptions? epubOptions = null, CancellationToken cancellationToken = default) =>
        document.ConvertToEpubWithEvidenceAsync(Combine(options, epubOptions, null), cancellationToken);

    internal static ChmConversionResult<byte[]> ConvertToEpubBytesWithEvidence(this ChmDocument document, ChmConversionOptions? options = null,
        EpubManuscriptOptions? epubOptions = null, EpubSaveOptions? writeOptions = null, CancellationToken cancellationToken = default) {
        var (bytes, report) = document.WriteEpub(Combine(options, epubOptions, writeOptions), cancellationToken);
        return new ChmConversionResult<byte[]>(bytes, (ChmConversionReport)report);
    }

    private static ChmEpubExportOptions Combine(ChmConversionOptions? options, EpubManuscriptOptions? epubOptions, EpubSaveOptions? writeOptions) {
        var export = new ChmEpubExportOptions { ConversionOptions = options ?? new ChmConversionOptions() };
        if (epubOptions != null) export.EpubOptions = epubOptions;
        if (writeOptions != null) export.Output = writeOptions;
        export.ConversionOptions.CopyOutputSettingsTo(export);
        return ChmEpubExportOptions.CreateEffective(export);
    }

    internal static async Task<EpubManuscriptResult> ConvertToEpubWithEvidenceAsync(this ChmDocument document,
        ChmEpubExportOptions effective, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        ChmConversionOptions configured = effective.ConversionOptions.Clone(); configured.EmbedImages = false;
        ChmConversionResult<HtmlConversionDocument> projected = document.ProjectHtmlDocument(configured, cancellationToken);
        EpubManuscriptOptions conversion = effective.EpubOptions.Clone();
        conversion.Title = conversion.Title ?? document.Title ?? "Compiled help";
        conversion.ResourceResolver = document.CreateResourceResolver();
        EpubManuscriptResult result = await EpubManuscript.ImportHtmlAsync(projected.Value, conversion, cancellationToken).ConfigureAwait(false);
        var diagnostics = projected.Report.Diagnostics.ToList();
        if (result.Succeeded) diagnostics.AddRange(RestoreNavigation(document, projected.Value, result.Publication, cancellationToken));
        return result.WithSourceReports(new ChmConversionReport(projected.Report.TopicPaths, diagnostics));
    }

    private static (byte[] Bytes, OfficeConversionReport Report) WriteEpub(this ChmDocument document, ChmEpubExportOptions effective,
        CancellationToken cancellationToken) =>
        Task.Run(() => document.WriteEpubAsync(effective, cancellationToken), cancellationToken).GetAwaiter().GetResult();

    private static async Task<(byte[] Bytes, OfficeConversionReport Report)> WriteEpubAsync(this ChmDocument document,
        ChmEpubExportOptions effective, CancellationToken cancellationToken) {
        EpubManuscriptResult imported = await document.ConvertToEpubWithEvidenceAsync(effective, cancellationToken).ConfigureAwait(false);
        EpubPublication publication = RequireImportedPublication(imported);
        byte[] bytes;
        EpubSaveReport written;
        try {
            using var output = new MemoryStream();
            written = publication.Save(output, effective.Output, cancellationToken);
            bytes = output.ToArray();
        } catch (Exception error) when (error is not OperationCanceledException and not OutOfMemoryException and not StackOverflowException) {
            throw OfficeConversionFailures.Output(imported.Report, error);
        }
        var report = new ChmConversionReport(document.SelectTopics(effective.ConversionOptions).Select(topic => topic.Path),
            imported.Report.Diagnostics.Concat(written.Diagnostics));
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return (bytes, report);
    }

    private static EpubPublication RequireImportedPublication(EpubManuscriptResult imported) {
        if (!imported.Succeeded)
            throw new OfficeConversionException("The CHM manuscript import failed. Inspect its report before publishing.", imported.Report);
        return imported.RequireValue();
    }

    private static IReadOnlyList<OfficeDiagnostic> RestoreNavigation(ChmDocument source, HtmlConversionDocument projection, EpubPublication publication, CancellationToken token) {
        var diagnostics = new List<OfficeDiagnostic>();
        var targets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var anchorTargets = new Dictionary<string, string>(StringComparer.Ordinal);
        // Only direct book sections are generated topic boundaries. Retained authored
        // sections may use the same annotation and must not supply navigation ownership.
        var paths = projection.Document.Body!.Children.Where(section => section.NamespaceUri == "http://www.w3.org/1999/xhtml" &&
                section.LocalName == "section" && section.HasAttribute("data-chm-topic"))
            .ToDictionary(section => section.GetAttribute("id")!, section => section.GetAttribute("data-chm-topic")!, StringComparer.Ordinal);
        foreach (var item in publication.Manifest.Where(item => item.MediaType == "application/xhtml+xml")) {
            token.ThrowIfCancellationRequested();
            foreach (var element in publication.GetContentXml(item.Id).Descendants()) {
                string? anchor = (string?)element.Attribute("id");
                if (anchor == null) continue;
                string target = item.Reference.ContainerPath + "#" + Uri.EscapeDataString(anchor);
                anchorTargets[anchor] = target;
                if (paths.TryGetValue(anchor, out string? path)) targets[path] = target;
            }
        }
        EpubNavigationEntry? Map(ChmNavigationItem item) {
            token.ThrowIfCancellationRequested();
            var children = item.Children.Select(Map).Where(child => child != null).Cast<EpubNavigationEntry>().ToArray();
            string? target = null;
            foreach (ChmLink link in item.Links) {
                ChmEntry? entry = source.FindEntry(link.Target);
                if (entry == null || !targets.TryGetValue(entry.Path, out string? topicTarget)) continue;
                int fragment = link.Target.IndexOf('#');
                string sectionAnchor = Uri.UnescapeDataString(topicTarget.Substring(topicTarget.IndexOf('#') + 1));
                string anchor = fragment < 0 ? sectionAnchor : sectionAnchor + "-" + Uri.UnescapeDataString(link.Target.Substring(fragment + 1));
                if (!anchorTargets.TryGetValue(anchor, out string? resolved)) {
                    resolved = topicTarget;
                    diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic("CHM_EPUB_NAVIGATION_FRAGMENT", global::OfficeIMO.OfficeDiagnosticSeverity.Warning, "A contents fragment is absent from the projected topic; navigation uses the topic heading.", link.Target, "OfficeIMO.Chm.Epub", OfficeConversionLossKind.Approximation));
                }
                target = resolved; break;
            }
            if (item.Links.Count > 1) diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic("CHM_EPUB_NAVIGATION_TARGETS", global::OfficeIMO.OfficeDiagnosticSeverity.Warning, "EPUB contents use one destination for a help contents item with several targets.", item.Name, "OfficeIMO.Chm.Epub", OfficeConversionLossKind.Omission));
            target = target ?? children.FirstOrDefault()?.Target;
            return target == null ? null : new EpubNavigationEntry(item.Name, target, children);
        }
        var navigation = source.TableOfContents.Select(Map).Where(item => item != null).Cast<EpubNavigationEntry>().ToList();
        var listed = new HashSet<string>(ChmDocument.EnumerateNavigation(source.TableOfContents).SelectMany(item => item.Links)
            .Select(link => source.FindEntry(link.Target)?.Path).Where(path => path != null).Cast<string>(), StringComparer.OrdinalIgnoreCase);
        foreach (ChmTopic topic in source.Topics) if (!listed.Contains(topic.Path) && targets.TryGetValue(topic.Path, out string? target))
            navigation.Add(new EpubNavigationEntry(topic.Title, target));
        if (navigation.Count != 0) publication.Navigation(navigation);
        return diagnostics;
    }
}

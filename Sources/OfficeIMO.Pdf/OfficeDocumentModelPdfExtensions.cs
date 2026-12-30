using OfficeIMO;
using OfficeIMO.Drawing;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Pdf;

/// <summary>Loss-aware PDF projection over the neutral document model.</summary>
internal static partial class OfficeDocumentModelPdfExtensions {
    private const string ConverterName = "OfficeIMO.Pdf";

    /// <summary>
    /// Projects neutral document content into a PDF document while merging source and PDF diagnostics.
    /// </summary>
    internal static PdfDocumentConversionResult ToPdfDocumentResult(
        this OfficeDocumentModel source,
        ReaderPdfExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(source);
        options = ReaderPdfExportOptions.CreateEffective(options);

        var report = new PdfConversionReport();
        AddSourceDiagnostics(source, report, cancellationToken);
        PdfCreateOptions pdfOptions = options.CreatePdfSnapshot();
        pdfOptions.UseContentStreamCompressionByDefault();
        pdfOptions.ReportDiagnosticsTo(report, ConverterName);
        PdfDocument document = PdfDocument.CreateForImportedLayout(pdfOptions);
        document.UpdateProperties(new PdfDocumentProperties {
            Title = source.Source.Title, Author = source.Source.Author, Subject = source.Source.Subject, Keywords = source.Source.Keywords
        }, cancellationToken: cancellationToken);
        OfficeRasterDecodeOptions rasterDecodeOptions = options.SnapshotRasterDecodeOptions();
        rasterDecodeOptions.MaxDecodedPixels = Math.Min(
            rasterDecodeOptions.MaxDecodedPixels, OfficeImagePdfCompatibility.DefaultMaxTranscodePixels);
        using var rasterCancellation = rasterDecodeOptions.CancellationToken.CanBeCanceled
            ? System.Threading.CancellationTokenSource.CreateLinkedTokenSource(rasterDecodeOptions.CancellationToken, cancellationToken)
            : null;
        rasterDecodeOptions.KeepDeepSamples = pdfOptions.FileVersion >= PdfFileVersion.Pdf15;
        rasterDecodeOptions.CancellationToken = rasterCancellation?.Token ?? cancellationToken;
        var identities = new ProjectionIdentitySet();
        AssetProjectionSummary assetSummary = default;

        if (!string.IsNullOrWhiteSpace(source.Source.Title)) document.H1(source.Source.Title!);
        if (options.IncludeMetadata) ComposeMetadata(document, source.Metadata);

        if (options.PagePolicy == PdfProjectionPagePolicy.ContinuousFlow && HasExplicitReadingOrder(source)) {
            assetSummary = ComposeReadingOrderedContent(document, source, identities, options, rasterDecodeOptions,
                !string.IsNullOrWhiteSpace(pdfOptions.CatalogUriBase), report, cancellationToken);
        } else if (source.Pages.Count > 0) {
            for (int index = 0; index < source.Pages.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeDocumentModelPage page = source.Pages[index];
                if (!string.IsNullOrWhiteSpace(page.Name)) document.H2(page.Name!);
                assetSummary = assetSummary.Combine(ComposeContent(
                    document,
                    identities.TakeBlocks(page.Blocks),
                    identities.TakeTables(page.Tables, page),
                    identities.TakeAssets(page.Assets),
                    identities.TakeLinks(page.Links),
                    identities.TakeForms(page.Forms),
                    options,
                    rasterDecodeOptions,
                    !string.IsNullOrWhiteSpace(pdfOptions.CatalogUriBase),
                    report,
                    BuildSourceLabel(source, page, index), cancellationToken));
                if (options.PagePolicy == PdfProjectionPagePolicy.PreserveSourcePages && index + 1 < source.Pages.Count) document.PageBreak();
            }

            assetSummary = assetSummary.Combine(ComposeContent(
                document,
                identities.TakeBlocks(source.Blocks),
                identities.TakeTables(source.Tables),
                identities.TakeAssets(source.Assets),
                identities.TakeLinks(source.Links),
                identities.TakeForms(source.Forms),
                options,
                rasterDecodeOptions,
                !string.IsNullOrWhiteSpace(pdfOptions.CatalogUriBase),
                report,
                source.Format + "/document", cancellationToken));
        } else {
            assetSummary = ComposeContent(
                document,
                identities.TakeBlocks(source.Blocks),
                identities.TakeTables(source.Tables),
                identities.TakeAssets(source.Assets),
                identities.TakeLinks(source.Links),
                identities.TakeForms(source.Forms),
                options,
                rasterDecodeOptions,
                !string.IsNullOrWhiteSpace(pdfOptions.CatalogUriBase),
                report,
                source.Format.ToString(), cancellationToken);
        }

        if (identities.HasAmbiguousTableProjection) report.Add(new PdfConversionWarning(ConverterName,
            "model-table-correlation-unassessed", source.Format + "/document",
            "Unlocated aggregate table content occurs in several page scopes. Correspondence is not inferred and all supplied entries are retained.",
            OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Unassessed));
        AddSourceSpecificPolicyEvidence(source, options, assetSummary, report);
        return new PdfDocumentConversionResult(document.CoverConvertedText(cancellationToken), report);
    }

    private static AssetProjectionSummary ComposeContent(
        PdfDocument document,
        IReadOnlyList<OfficeDocumentModelBlock> blocks,
        IReadOnlyList<OfficeDocumentModelTable> tables,
        IReadOnlyList<OfficeDocumentModelAsset> assets,
        IReadOnlyList<OfficeDocumentModelLink> links,
        IReadOnlyList<OfficeDocumentModelFormField> forms,
        ReaderPdfExportOptions options,
        OfficeRasterDecodeOptions rasterDecodeOptions,
        bool allowRelativeUriLinks,
        PdfConversionReport report,
        string sourceLabel, System.Threading.CancellationToken cancellationToken) {
        ComposeBlocksAndTables(document, blocks, tables, report, sourceLabel, cancellationToken);
        AssetProjectionSummary assetSummary = ComposeAssets(document, assets, options.AssetPolicy, rasterDecodeOptions, report, sourceLabel, cancellationToken);
        ComposeLinks(document, links, options.LinkPolicy, allowRelativeUriLinks, report, sourceLabel, cancellationToken);
        ComposeForms(document, forms, options.FormPolicy, report, sourceLabel, cancellationToken);
        return assetSummary;
    }

    private static void ComposeBlocksAndTables(
        PdfDocument document,
        IReadOnlyList<OfficeDocumentModelBlock> blocks,
        IReadOnlyList<OfficeDocumentModelTable> tables,
        PdfConversionReport report,
        string sourceLabel, System.Threading.CancellationToken cancellationToken) {
        var matchedBlocks = new HashSet<OfficeDocumentModelBlock>(ReferenceIdentityComparer<OfficeDocumentModelBlock>.Instance);
        var items = new List<ProjectionContentItem>(blocks.Count + tables.Count);
        for (int tableIndex = 0; tableIndex < tables.Count; tableIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDocumentModelTable table = tables[tableIndex];
            OfficeDocumentModelBlock? correlated = FindCorrelatedTableBlock(blocks, table, matchedBlocks, out int correlatedIndex);
            if (correlated != null) matchedBlocks.Add(correlated);
            items.Add(ProjectionContentItem.ForTable(
                table,
                tableIndex,
                correlated?.Location,
                correlatedIndex >= 0 ? correlatedIndex : blocks.Count + tableIndex));
        }
        for (int blockIndex = 0; blockIndex < blocks.Count; blockIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDocumentModelBlock block = blocks[blockIndex];
            if (matchedBlocks.Contains(block)) continue;
            items.Add(ProjectionContentItem.ForBlock(block, blockIndex));
        }

        foreach (ProjectionContentItem item in items.OrderBy(static item => item.LogicalOrder ?? long.MaxValue)
            .ThenBy(static item => item.Position).ThenBy(static item => item.InsertionIndex)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (item.Block != null) ComposeBlock(document, item.Block);
            else ComposeTable(document, item.Table!, item.TableIndex, report, sourceLabel);
        }
    }

    private static void ComposeBlock(PdfDocument document, OfficeDocumentModelBlock block) {
        if (string.IsNullOrWhiteSpace(block.Text)) return;
        string kind = block.Kind ?? string.Empty;
        if (ContainsOrdinalIgnoreCase(kind, "heading")) {
            int level = block.Level ?? 2;
            if (level <= 1) document.H1(block.Text);
            else if (level == 2) document.H2(block.Text);
            else document.H3(block.Text);
        } else if (ContainsOrdinalIgnoreCase(kind, "list")) {
            document.Bullets(new[] { block.Text });
        } else {
            document.Paragraph(paragraph => paragraph.AddText(block.Text));
        }
    }

    private static void ComposeTable(PdfDocument document, OfficeDocumentModelTable table, int tableIndex, PdfConversionReport report, string sourceLabel) {
        if (!string.IsNullOrWhiteSpace(table.Title)) document.H3(table.Title!);
        var rows = new List<string[]>();
        if (table.Columns.Count > 0) rows.Add(table.Columns.ToArray());
        rows.AddRange(table.Rows.Select(static row => row.ToArray()));
        if (rows.Count > 0) document.Table(rows, style: new PdfTableStyle { HeaderRowCount = table.Columns.Count > 0 ? 1 : 0 });
        if (table.Truncated) {
            report.Add(Warning("pdf-projection-table-truncated", sourceLabel + "/table-" + tableIndex, "The normalized source table was truncated before PDF projection."));
        }
    }

    private static AssetProjectionSummary ComposeAssets(
        PdfDocument document,
        IReadOnlyList<OfficeDocumentModelAsset> assets,
        PdfProjectionAssetPolicy policy,
        OfficeRasterDecodeOptions rasterDecodeOptions,
        PdfConversionReport report,
        string sourceLabel, System.Threading.CancellationToken cancellationToken) {
        if (assets.Count == 0) return default;
        int imageCandidates = assets.Count(IsImageCandidate);
        if (policy == PdfProjectionAssetPolicy.Omit) {
            report.Add(Warning("pdf-projection-assets-omitted", sourceLabel, assets.Count + " normalized assets were omitted by policy."));
            return new AssetProjectionSummary(imageCandidates, embedded: 0, listed: 0, omitted: assets.Count);
        }

        document.H3("Assets");
        int embedded = 0;
        int listed = 0;
        foreach (OfficeDocumentModelAsset asset in assets) {
            cancellationToken.ThrowIfCancellationRequested();
            string label = asset.Title ?? asset.FileName ?? asset.Id ?? "asset";
            if (policy == PdfProjectionAssetPolicy.EmbedSupportedImages &&
                asset.PayloadBytes != null &&
                TryPreparePdfImage(asset.PayloadBytes, rasterDecodeOptions, report, sourceLabel + "/" + label, out byte[] imageBytes, out OfficeImageInfo? info)) {
                double pixelWidth = Math.Max(1D, info?.Width ?? asset.Width ?? 320);
                double pixelHeight = Math.Max(1D, info?.Height ?? asset.Height ?? 180);
                double width = Math.Min(480D, pixelWidth * 0.75D);
                double height = pixelHeight * width / pixelWidth;
                document.Image(imageBytes, width, height, style: new PdfImageStyle {
                    ScaleDownToFit = true,
                    AltText = label
                });
                embedded++;
                continue;
            }

            document.Paragraph(paragraph => { paragraph.AddText(label).SetBold(); paragraph.AddText(BuildAssetSuffix(asset)); });
            listed++;
            if (policy == PdfProjectionAssetPolicy.EmbedSupportedImages && asset.PayloadBytes != null) {
                report.Add(Warning("pdf-projection-asset-listed-not-embedded", sourceLabel + "/" + label, "The asset payload is not part of the shared PDF raster contract and was represented as metadata."));
            }
        }
        return new AssetProjectionSummary(imageCandidates, embedded, listed, omitted: 0);
    }

    private static bool TryPreparePdfImage(
        byte[] sourceBytes,
        OfficeRasterDecodeOptions rasterDecodeOptions,
        PdfConversionReport report,
        string sourceLabel,
        out byte[] imageBytes,
        out OfficeImageInfo? imageInfo) {
        imageBytes = Array.Empty<byte>();
        imageInfo = null;
        bool identified = OfficeImageReader.TryIdentify(sourceBytes, null, out OfficeImageInfo identifiedInfo);
        bool isDirectPdfImage = identifiedInfo.Format == OfficeImageFormat.Jpeg ||
            (identifiedInfo.Format == OfficeImageFormat.Png &&
             OfficePngReader.TryGetFrameCount(sourceBytes, out int pngFrameCount) &&
             pngFrameCount == 1);
        if (identified &&
            rasterDecodeOptions.FrameIndex == 0 &&
            isDirectPdfImage &&
            OfficeImagePdfCompatibility.TryValidate(sourceBytes, out imageInfo, out _)) {
            imageBytes = sourceBytes;
            return true;
        }

        // The shared decoder applies the captured pixel ceiling to the selected frame/page.
        // The first TIFF page can have different dimensions and cannot preflight that selection.
        if (!identified) return false;
        if (identifiedInfo.Format is OfficeImageFormat.Svg or OfficeImageFormat.Emf or OfficeImageFormat.Wmf) {
            rasterDecodeOptions = rasterDecodeOptions.Clone();
            rasterDecodeOptions.MaxDecodedPixels = Math.Min(rasterDecodeOptions.MaxDecodedPixels, OfficeImagePdfCompatibility.MaxVectorRasterPixels);
        }

        bool converted = OfficeImagePngConverter.TryConvertToPng(
            sourceBytes,
            rasterDecodeOptions,
            out byte[] normalizedPng,
            out OfficeRasterDecodeInfo decodeInfo);
        if (decodeInfo.IsAnimated) {
            if (converted && decodeInfo.AnimationDiscarded) {
                report.Add(Warning(
                    "pdf-projection-asset-animation-frame-selected",
                    sourceLabel,
                    "Frame " + decodeInfo.SelectedFrameIndex + " of " + decodeInfo.FrameCount + " was embedded as a static image; remaining animation frames were not retained."));
            } else {
                string code = rasterDecodeOptions.FrameLossPolicy == OfficeRasterFrameLossPolicy.RejectMultipleFrames
                    ? "pdf-projection-asset-animation-rejected"
                    : "pdf-projection-asset-animation-not-supported";
                report.Add(Warning(code, sourceLabel, decodeInfo.Diagnostic ?? "The animated raster asset could not be represented as a static PDF image."));
            }
        }
        if (converted && decodeInfo.ColorNote is string colorNote)
            report.Add(Warning(global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, sourceLabel, colorNote));
        if (converted && decodeInfo.ReducedFromBits > 0)
            report.Add(new PdfConversionWarning("OfficeIMO.Pdf", global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, sourceLabel,
                OfficeDeepSamples.ReducedMessage(decodeInfo.ReducedFromBits), OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None));
        if (!converted || !OfficeImagePdfCompatibility.TryValidate(normalizedPng, out OfficeImageInfo? normalizedInfo, out _)) return false;

        imageBytes = normalizedPng;
        imageInfo = normalizedInfo;
        return true;
    }

    private static OfficeDocumentModelBlock? FindCorrelatedTableBlock(
        IReadOnlyList<OfficeDocumentModelBlock> blocks,
        OfficeDocumentModelTable table,
        HashSet<OfficeDocumentModelBlock> matchedBlocks,
        out int blockIndex) {
        for (int index = 0; index < blocks.Count; index++) {
            OfficeDocumentModelBlock block = blocks[index];
            if (!matchedBlocks.Contains(block) && IsTableBlock(block) && TableMatchesBlock(table, block)) {
                blockIndex = index;
                return block;
            }
        }
        blockIndex = -1;
        return null;
    }

    private static bool IsTableBlock(OfficeDocumentModelBlock block) =>
        string.Equals(block.Kind, "table", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(block.Location?.SourceBlockKind, "table", StringComparison.OrdinalIgnoreCase);

    private static bool TableMatchesBlock(OfficeDocumentModelTable table, OfficeDocumentModelBlock block) {
        OfficeDocumentModelLocation? tableLocation = table.Location;
        OfficeDocumentModelLocation? blockLocation = block.Location;
        if (tableLocation?.LogicalOrder.HasValue == true && blockLocation?.LogicalOrder.HasValue == true &&
            tableLocation.LogicalOrder != blockLocation.LogicalOrder) return false;
        string? tableAnchor = tableLocation?.BlockAnchor;
        if (!string.IsNullOrWhiteSpace(tableAnchor) &&
            (string.Equals(tableAnchor, block.Id, StringComparison.Ordinal) ||
             string.Equals(tableAnchor, blockLocation?.BlockAnchor, StringComparison.Ordinal))) return true;
        if (tableLocation?.TableIndex.HasValue == true &&
            blockLocation?.TableIndex.HasValue == true &&
            tableLocation.TableIndex == blockLocation.TableIndex &&
            SameContainer(tableLocation, blockLocation)) return true;
        return tableLocation?.SourceBlockIndex.HasValue == true &&
               blockLocation?.SourceBlockIndex.HasValue == true &&
               tableLocation.SourceBlockIndex == blockLocation.SourceBlockIndex &&
               SameContainer(tableLocation, blockLocation);
    }

    private static bool SameContainer(OfficeDocumentModelLocation left, OfficeDocumentModelLocation right) =>
        left.PageNumber == right.PageNumber &&
        left.Slide == right.Slide &&
        string.Equals(left.Sheet, right.Sheet, StringComparison.Ordinal) &&
        string.Equals(left.Path, right.Path, StringComparison.Ordinal);

    private static void ComposeLinks(
        PdfDocument document,
        IReadOnlyList<OfficeDocumentModelLink> links,
        PdfProjectionLinkPolicy policy,
        bool allowRelativeUriLinks,
        PdfConversionReport report,
        string sourceLabel, System.Threading.CancellationToken cancellationToken) {
        if (links.Count == 0) return;
        if (policy == PdfProjectionLinkPolicy.Omit) {
            report.Add(Warning("pdf-projection-links-omitted", sourceLabel, links.Count + " normalized links were omitted by policy."));
            return;
        }

        document.H3("Links");
        foreach (OfficeDocumentModelLink link in links) {
            cancellationToken.ThrowIfCancellationRequested();
            string text = link.Text ?? link.Uri ?? link.DestinationName ?? link.RemoteFile ?? link.Id ?? "link";
            bool canPreserveUri = Uri.TryCreate(link.Uri, UriKind.RelativeOrAbsolute, out Uri? uri) &&
                (uri.IsAbsoluteUri || allowRelativeUriLinks);
            if (policy == PdfProjectionLinkPolicy.PreserveUriLinks && canPreserveUri) {
                document.Paragraph(paragraph => paragraph.AddHyperlink(text, link.Uri!));
            } else {
                string target = link.DestinationName ?? link.RemoteDestinationName ?? link.RemoteFile ?? link.Uri ?? string.Empty;
                document.Paragraph(paragraph => paragraph.AddText(string.IsNullOrWhiteSpace(target) ? text : text + ": " + target));
                if (policy == PdfProjectionLinkPolicy.PreserveUriLinks) {
                    report.Add(Warning("pdf-projection-navigation-listed", sourceLabel + "/" + text, "A non-URI navigation target was represented as text."));
                }
            }
        }
    }

    private static void ComposeForms(PdfDocument document, IReadOnlyList<OfficeDocumentModelFormField> forms, PdfProjectionFormPolicy policy, PdfConversionReport report, string sourceLabel, System.Threading.CancellationToken cancellationToken) {
        if (forms.Count == 0) return;
        if (policy == PdfProjectionFormPolicy.Omit) {
            report.Add(Warning("pdf-projection-forms-omitted", sourceLabel, forms.Count + " normalized form fields were omitted by policy."));
            return;
        }
        document.H3("Form values");
        document.Table(forms.Select(static field => new[] { field.Name ?? field.Id, field.Value ?? string.Empty, field.Kind }), style: new PdfTableStyle { HeaderRowCount = 0 });
        report.Add(Warning("pdf-projection-forms-rendered-static", sourceLabel, "Source form fields were rendered as current values rather than recreated as interactive controls."));
    }

    private static void ComposeMetadata(PdfDocument document, IReadOnlyList<OfficeDocumentModelMetadataEntry> metadata) {
        if (metadata.Count == 0) return;
        string[][] rows = metadata
            .Where(static entry => !string.IsNullOrWhiteSpace(entry.Name))
            .Select(static entry => new[] { entry.Name, entry.Value ?? string.Empty })
            .ToArray();
        if (rows.Length > 0) {
            document.Table(rows, style: new PdfTableStyle { HeaderRowCount = 0, BandedRowFill = null, SpacingAfter = global::OfficeIMO.OfficeLength.Points(10) });
        }
    }

    private static void AddSourceDiagnostics(OfficeDocumentModel source, PdfConversionReport report, System.Threading.CancellationToken cancellationToken) {
        foreach (OfficeDocumentModelDiagnostic diagnostic in source.Diagnostics) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDiagnosticSeverity severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error
                ? OfficeDiagnosticSeverity.Error
                : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                    ? OfficeDiagnosticSeverity.Information
                    : OfficeDiagnosticSeverity.Warning;
            OfficeConversionLossKind lossKind = severity == OfficeDiagnosticSeverity.Error
                ? OfficeConversionLossKind.Failure
                : severity == OfficeDiagnosticSeverity.Information
                    ? OfficeConversionLossKind.None
                    : OfficeConversionLossKind.Approximation;
            // Source adapters retain the category separately from presentation severity.
            if (severity != OfficeDiagnosticSeverity.Error &&
                diagnostic.Attributes.TryGetValue("lossKind", out string? value) &&
                Enum.TryParse(value, out OfficeConversionLossKind sourceLoss) &&
#if NET8_0_OR_GREATER
                Enum.IsDefined(sourceLoss)) {
#else
                Enum.IsDefined(typeof(OfficeConversionLossKind), sourceLoss)) {
#endif
                lossKind = sourceLoss;
            }
            report.Add(new PdfConversionWarning(
                ConverterName,
                string.IsNullOrWhiteSpace(diagnostic.Code) ? "pdf-projection-source-diagnostic" : diagnostic.Code,
                diagnostic.Source ?? source.Format.ToString(),
                diagnostic.Message,
                severity,
                lossKind,
                details: diagnostic.Attributes));
        }
    }

    private static void AddSourceSpecificPolicyEvidence(
        OfficeDocumentModel source,
        ReaderPdfExportOptions options,
        AssetProjectionSummary assetSummary,
        PdfConversionReport report) {
        if (source.Format == OfficeDocumentFormat.Email) {
            report.Add(Information("pdf-projection-email-policy", "Email", "Email body content follows normalized block order; attachments follow the configured asset policy (" + options.AssetPolicy + ")."));
        } else if (source.Format == OfficeDocumentFormat.Epub) {
            report.Add(Information("pdf-projection-epub-policy", "EPUB", "Book resources follow the configured asset policy and normalized chapters follow the configured page policy (" + options.PagePolicy + ")."));
        } else if (source.Format == OfficeDocumentFormat.Visio) {
            if (assetSummary.ImageCandidates == 0) {
                report.Add(Warning("pdf-projection-visio-semantic-fallback", "Visio", "No raster preview was available, so diagram pages were projected through normalized semantic content."));
            } else if (options.AssetPolicy == PdfProjectionAssetPolicy.EmbedSupportedImages && assetSummary.Embedded > 0) {
                report.Add(Information("pdf-projection-visio-preview-embedded", "Visio", assetSummary.Embedded + " diagram preview image(s) were embedded; semantic page content remains searchable."));
            } else if (options.AssetPolicy == PdfProjectionAssetPolicy.ListMetadata) {
                report.Add(Information("pdf-projection-visio-preview-listed", "Visio", "Diagram preview assets were listed as metadata by policy and were not embedded; semantic page content remains searchable."));
            } else if (options.AssetPolicy == PdfProjectionAssetPolicy.Omit) {
                report.Add(Information("pdf-projection-visio-preview-omitted", "Visio", "Diagram preview assets were omitted by policy; semantic page content remains searchable."));
            } else {
                report.Add(Warning("pdf-projection-visio-preview-not-embedded", "Visio", "Diagram preview assets were available but could not be embedded through the configured shared raster policy; semantic page content remains searchable."));
            }
        }
    }

    private static bool IsImageCandidate(OfficeDocumentModelAsset asset) =>
        ContainsOrdinalIgnoreCase(asset.Kind, "image") ||
        ContainsOrdinalIgnoreCase(asset.Kind, "preview") ||
        (asset.MediaType?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) ?? false) ||
        (asset.PayloadBytes != null && OfficeImageReader.TryIdentify(asset.PayloadBytes, null, out _));

    private static string BuildSourceLabel(OfficeDocumentModel source, OfficeDocumentModelPage page, int index) =>
        source.Format + "/" + (page.Name ?? "page-" + (page.Number ?? index + 1).ToString(CultureInfo.InvariantCulture));

    private static bool ContainsOrdinalIgnoreCase(string value, string candidate) =>
        CultureInfo.InvariantCulture.CompareInfo.IndexOf(value, candidate, CompareOptions.IgnoreCase) >= 0;

    private static string BuildAssetSuffix(OfficeDocumentModelAsset asset) {
        var parts = new List<string>();
        if (!string.IsNullOrWhiteSpace(asset.MediaType)) parts.Add(asset.MediaType!);
        if (asset.LengthBytes.HasValue) parts.Add(asset.LengthBytes.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) + " bytes");
        return parts.Count == 0 ? string.Empty : " (" + string.Join(", ", parts) + ")";
    }

    private static PdfConversionWarning Warning(string code, string source, string message) =>
        new PdfConversionWarning(ConverterName, code, source, message);

    private static PdfConversionWarning Information(string code, string source, string message) =>
        new PdfConversionWarning(ConverterName, code, source, message, OfficeDiagnosticSeverity.Information);

    private readonly struct AssetProjectionSummary {
        internal AssetProjectionSummary(int imageCandidates, int embedded, int listed, int omitted) {
            ImageCandidates = imageCandidates;
            Embedded = embedded;
            Listed = listed;
            Omitted = omitted;
        }

        internal int ImageCandidates { get; }
        internal int Embedded { get; }
        internal int Listed { get; }
        internal int Omitted { get; }

        internal AssetProjectionSummary Combine(AssetProjectionSummary other) =>
            new AssetProjectionSummary(
                ImageCandidates + other.ImageCandidates,
                Embedded + other.Embedded,
                Listed + other.Listed,
                Omitted + other.Omitted);
    }

    private readonly struct ProjectionContentItem {
        private ProjectionContentItem(
            OfficeDocumentModelBlock? block,
            OfficeDocumentModelTable? table,
            int tableIndex,
            OfficeDocumentModelLocation? location,
            int insertionIndex,
            OfficeDocumentModelLocation? fallbackLocation = null) {
            Block = block;
            Table = table;
            TableIndex = tableIndex;
            Position = GetPosition(location);
            LogicalOrder = location?.LogicalOrder ?? fallbackLocation?.LogicalOrder;
            InsertionIndex = insertionIndex;
        }

        internal OfficeDocumentModelBlock? Block { get; }
        internal OfficeDocumentModelTable? Table { get; }
        internal int TableIndex { get; }
        internal int Position { get; }
        internal long? LogicalOrder { get; }
        internal int InsertionIndex { get; }

        internal static ProjectionContentItem ForBlock(OfficeDocumentModelBlock block, int insertionIndex) =>
            new ProjectionContentItem(block, null, -1, block.Location, insertionIndex);

        internal static ProjectionContentItem ForTable(
            OfficeDocumentModelTable table,
            int tableIndex,
            OfficeDocumentModelLocation? correlatedLocation,
            int insertionIndex) =>
            new ProjectionContentItem(null, table, tableIndex, correlatedLocation ?? table.Location, insertionIndex, table.Location);

        private static int GetPosition(OfficeDocumentModelLocation? location) =>
            location?.SourceBlockIndex
            ?? location?.BlockIndex
            ?? location?.StartLine
            ?? location?.NormalizedStartLine
            ?? int.MaxValue;
    }

    private sealed class ProjectionIdentitySet {
        private readonly HashSet<string> _blocks = new HashSet<string>(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _tableOccurrences = new Dictionary<string, int>(StringComparer.Ordinal);
        private readonly Dictionary<string, TableProjectionCandidate?> _pageTableCandidates = new Dictionary<string, TableProjectionCandidate?>(StringComparer.Ordinal);
        private readonly HashSet<string> _assets = new HashSet<string>(StringComparer.Ordinal);
        private readonly HashSet<string> _links = new HashSet<string>(StringComparer.Ordinal);
        private readonly HashSet<string> _forms = new HashSet<string>(StringComparer.Ordinal);
        internal bool HasAmbiguousTableProjection { get; private set; }

        internal List<OfficeDocumentModelBlock> TakeBlocks(IReadOnlyList<OfficeDocumentModelBlock> items) =>
            Take(items, _blocks, OfficeDocumentModelIdentity.BuildBlockIdentity);

        internal List<OfficeDocumentModelTable> TakeTables(IReadOnlyList<OfficeDocumentModelTable> items) =>
            TakeTableOccurrences(items, null);

        internal List<OfficeDocumentModelTable> TakeTables(IReadOnlyList<OfficeDocumentModelTable> items, OfficeDocumentModelPage page) =>
            TakeTableOccurrences(items, page);

        private List<OfficeDocumentModelTable> TakeTableOccurrences(IReadOnlyList<OfficeDocumentModelTable> items, OfficeDocumentModelPage? page) {
            var result = new List<OfficeDocumentModelTable>(items.Count);
            var collectionOccurrences = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (OfficeDocumentModelTable item in items) {
                if (item == null) continue;
                string identity = page == null ? OfficeDocumentModelIdentity.BuildTableOccurrenceIdentity(item)
                    : OfficeDocumentModelIdentity.BuildTableCollectionIdentity(item, page);
                string content = OfficeDocumentModelIdentity.BuildTableContentIdentity(item);
                if (page != null) {
                    if (!_pageTableCandidates.TryGetValue(content, out TableProjectionCandidate? previous))
                        _pageTableCandidates.Add(content, new TableProjectionCandidate(identity, item, page));
                    else if (previous != null && previous.Identity != identity)
                        _pageTableCandidates[content] = null;
                } else if (!_tableOccurrences.ContainsKey(identity)
                    && _pageTableCandidates.TryGetValue(content, out TableProjectionCandidate? candidate)) {
                    if (candidate != null && OfficeDocumentModelIdentity.TableLocationMatches(item.Location, candidate.Table.Location, candidate.Page)) {
                        // Missing aggregate coordinates can be reconciled only when the source
                        // content identifies one page occurrence group and known coordinates agree.
                        identity = candidate.Identity;
                    } else if (candidate == null && item.Location?.LogicalOrder == null && item.Location?.PageNumber == null
                        && item.Location?.Slide == null && string.IsNullOrWhiteSpace(item.Location?.Sheet)) {
                        HasAmbiguousTableProjection = true;
                    }
                }
                collectionOccurrences.TryGetValue(identity, out int count);
                collectionOccurrences[identity] = ++count;
                _tableOccurrences.TryGetValue(identity, out int previousCount);
                if (count > previousCount) {
                    _tableOccurrences[identity] = count;
                    result.Add(item);
                }
            }
            return result;
        }

        private sealed class TableProjectionCandidate {
            internal TableProjectionCandidate(string identity, OfficeDocumentModelTable table, OfficeDocumentModelPage page) {
                Identity = identity; Table = table; Page = page;
            }
            internal string Identity { get; }
            internal OfficeDocumentModelTable Table { get; }
            internal OfficeDocumentModelPage Page { get; }
        }

        internal List<OfficeDocumentModelAsset> TakeAssets(IReadOnlyList<OfficeDocumentModelAsset> items) =>
            Take(items, _assets, OfficeDocumentModelIdentity.BuildAssetIdentity);

        internal List<OfficeDocumentModelLink> TakeLinks(IReadOnlyList<OfficeDocumentModelLink> items) =>
            Take(items, _links, OfficeDocumentModelIdentity.BuildLinkIdentity);

        internal List<OfficeDocumentModelFormField> TakeForms(IReadOnlyList<OfficeDocumentModelFormField> items) =>
            Take(items, _forms, OfficeDocumentModelIdentity.BuildFormIdentity);

        private static List<T> Take<T>(IReadOnlyList<T> items, HashSet<string> seen, Func<T, string> identity) where T : class {
            var result = new List<T>(items.Count);
            foreach (T item in items) {
                if (item != null && seen.Add(identity(item))) result.Add(item);
            }
            return result;
        }
    }

    private sealed class ReferenceIdentityComparer<T> : IEqualityComparer<T> where T : class {
        internal static ReferenceIdentityComparer<T> Instance { get; } = new ReferenceIdentityComparer<T>();

        private ReferenceIdentityComparer() {
        }

        public bool Equals(T? x, T? y) => ReferenceEquals(x, y);
        public int GetHashCode(T obj) => RuntimeHelpers.GetHashCode(obj);
    }
}

using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Html;

/// <summary>
/// Extension methods for importing semantic OfficeIMO PowerPoint HTML.
/// </summary>
public static partial class HtmlPowerPointConverterExtensions {
    internal static HtmlToPowerPointResult ConvertToPowerPointWithEvidence(this HtmlConversionDocument document, HtmlPowerPointExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        const HtmlCssMediaContext mediaContext = HtmlCssMediaContext.Screen;
        IHtmlDocument adapterDocument = document.CreateNativeDocumentForConversion(mediaContext);
        HtmlPowerPointExportOptions resolved = HtmlPowerPointExportOptions.CreateEffective(options);
        HtmlUrlPolicy adapterHyperlinkPolicy = resolved.HyperlinkUrlPolicy;
        resolved.HyperlinkUrlPolicy = HtmlUrlPolicy.Intersect(document.HyperlinkUrlPolicy, resolved.HyperlinkUrlPolicy);
        resolved.NormalizedHyperlinkUrlPolicy = resolved.HyperlinkUrlPolicy.Clone();
        resolved.NormalizedHyperlinkUrlPolicy.ResolvedUrlTransform = adapterHyperlinkPolicy.ResolvedUrlTransform;
        bool targetSemantic = resolved.Mode != HtmlImportMode.Generic
            && (resolved.Mode == HtmlImportMode.Semantic
                || OfficeHtmlSemanticEnvelope.Inspect(adapterDocument, "powerpoint").IsPresent
                || adapterDocument.QuerySelector("section.officeimo-slide") != null);
        HtmlEditableLayoutProjection? editableLayout = resolved.ImportEditableLayoutRegions && !targetSemantic
            && HtmlEditableLayoutProjector.MayContainEditableLayoutRegions(document, HtmlEditableLayoutRegionKinds.All)
            ? HtmlEditableLayoutProjector.ProjectPreservingMixedInlineContent(
                document, mediaContext: mediaContext, preserveNestedImagePlacement: false,
                preserveMixedInlineEdgeSequences: false)
            : null;
        HtmlSemanticDocument semanticDocument = editableLayout == null
            ? document.CreateSemanticDocumentForConversion(mediaContext)
            : HtmlEditableLayoutProjector.BuildRemainingSemanticDocument(editableLayout, mediaContext, document.Limits);
        IEnumerable<HtmlDiagnostic> diagnostics = editableLayout == null
            ? document.Diagnostics
            : document.Diagnostics.Concat(editableLayout.Diagnostics);
        return ImportDocument(adapterDocument, semanticDocument, document.Trust, resolved, diagnostics, editableLayout);
    }

    private static HtmlToPowerPointResult ImportDocument(
        IHtmlDocument document,
        HtmlSemanticDocument semanticDocument,
        HtmlInputTrust trust,
        HtmlPowerPointExportOptions options,
        IEnumerable<HtmlDiagnostic>? initialDiagnostics = null,
        HtmlEditableLayoutProjection? editableLayout = null) {
        PptCore.PowerPointDocument presentation = PptCore.PowerPointDocument.CreateForImport();
        var result = new HtmlToPowerPointResult(presentation);
        if (initialDiagnostics != null) {
            foreach (HtmlDiagnostic diagnostic in initialDiagnostics) result.AddImportDiagnostic(diagnostic);
        }
        var budget = new HtmlImportBudget(options.Limits);
        OfficeHtmlSemanticEnvelopeInfo envelope = OfficeHtmlSemanticEnvelope.Inspect(document, "powerpoint");
        IReadOnlyList<IElement> slideSections = OfficeHtmlSemanticEnvelope
            .SelectOwnedContainers(document, envelope, "section.officeimo-slide");
        bool useSemantic = options.Mode != HtmlImportMode.Generic
            && (options.Mode == HtmlImportMode.Semantic || envelope.IsPresent || slideSections.Count > 0);
        if (useSemantic && !envelope.IsSupported) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticSchemaUnsupported,
                "The semantic HTML envelope does not use a supported PowerPoint source and schema version.",
                OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Failure,
                detail: "source=" + envelope.ActualSource + "; version=" + envelope.SchemaVersion);
            return result;
        }
        if (useSemantic && !envelope.CanRestoreTargetSpecific(trust)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticRestorationTrustRequired,
                "Target-specific PowerPoint restoration was not applied because the v2 envelope requires caller-trusted input.",
                OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Approximation,
                detail: "restoration=" + envelope.RestorationMode);
            ImportGenericDocument(semanticDocument, presentation, options, result, budget, editableLayout);
            return result;
        }

        if (!useSemantic) {
            foreach (IElement embedded in (semanticDocument.VisibleDocument ?? document).QuerySelectorAll("iframe,object,embed,video,audio")) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Embedded HTML content was left out because slides have no equivalent for it.",
                    lossKind: OfficeConversionLossKind.Omission, source: embedded.LocalName);
            }
            ImportGenericDocument(semanticDocument, presentation, options, result, budget, editableLayout);
            return result;
        }

        if (envelope.IsPresent && envelope.IsLegacy) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticSchemaLegacy,
                "Legacy PowerPoint semantic HTML without an explicit schema version was imported using version 1 compatibility rules.",
                OfficeDiagnosticSeverity.Information);
        }

        if (slideSections.Count == 0) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticContentMissing,
                "No semantic PowerPoint slide sections were found.", OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Failure);
            return result;
        }

        for (int slideIndex = 0; slideIndex < slideSections.Count; slideIndex++) {
            IElement slideSection = slideSections[slideIndex];
            if (!budget.TryReserveSemanticContainer(out string containerLimit)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                    "Additional semantic slides were omitted because the shared import limit was reached.",
                    OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission, detail: containerLimit);
                break;
            }

            PptCore.PowerPointSlide slide = presentation.AddSlide();
            HtmlSemanticSection? semanticSection = slideIndex < semanticDocument.Sections.Count
                ? semanticDocument.Sections[slideIndex]
                : null;
            ImportSlide(slideSection, semanticSection, slide, options, result, budget);
            if (IsTrueAttribute(slideSection.GetAttribute("data-officeimo-hidden"))) {
                slide.Hidden = true;
            }
        }

        return result;
    }

    private static PptCore.PowerPointDocument GetPresentationOrThrow(HtmlToPowerPointResult result) {
        if (result.Succeeded) return result.Value;

        result.Value.Dispose();
        throw new HtmlConversionException(result.Report.NativeDiagnostics);
    }

    private static void ImportSlide(IElement section, HtmlSemanticSection? semanticSection, PptCore.PowerPointSlide slide, HtmlPowerPointExportOptions options, HtmlToPowerPointResult result, HtmlImportBudget budget) {
        result.Slides++;
        ImportSemanticShapes(section, semanticSection, slide, options, result, budget);

        if (options.ImportNotes) {
            ImportNotes(section, slide, result, budget);
        }
    }

    private static bool IsTrueAttribute(string? value) =>
        string.Equals(value, "true", StringComparison.OrdinalIgnoreCase)
        || string.Equals(value, "1", StringComparison.Ordinal);

    private static void ImportPicture(IElement item, PptCore.PowerPointSlide slide, HtmlToPowerPointResult result, HtmlImportBudget budget, HtmlPowerPointExportOptions options, ref double fallbackTop, double fallbackLeft = 720D) {
        IElement? image = IsElement(item, "img") && item.HasAttribute("src") ? item : item.QuerySelector("img[src]");
        if (image == null || !HtmlImageDataUri.TryParse(image.GetAttribute("src"), out HtmlImageDataUri dataUri)) {
            return;
        }

        if (!TryGetImagePartType(dataUri.MediaType, out OfficeImageFormat imagePartType)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ResourceTypeUnsupported,
                "Picture inventory item '" + NormalizeText(item.QuerySelector(".officeimo-feature-label")?.TextContent) + "' used unsupported media type '" + dataUri.MediaType + "' and was not imported.", lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        if (!budget.TryReserveImageWithShape(dataUri, out HtmlImportBudgetReservation imageReservation, out string imageLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                "An embedded slide picture was omitted because the shared import limit was reached.",
                lossKind: OfficeConversionLossKind.Omission, detail: imageLimit);
            return;
        }

        using HtmlImportBudgetReservation imageReservationScope = imageReservation;
        if (!dataUri.TryDecodeBytes(out byte[] bytes)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ResourceDecodeFailed,
                "Picture inventory item '" + NormalizeText(item.QuerySelector(".officeimo-feature-label")?.TextContent) + "' could not be decoded.", lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        ReadPictureSize(item, budget, result, out double width, out double height);
        ReadPicturePosition(item, fallbackLeft, fallbackTop, budget, result, out double left, out double pictureTop);
        using var stream = new MemoryStream(bytes);
        PptCore.PowerPointImage picture = slide.AddImage(stream, OfficeIMO.OfficeLength.Points(left), OfficeIMO.OfficeLength.Points(pictureTop), OfficeIMO.OfficeLength.Points(width), OfficeIMO.OfficeLength.Points(height));
        // Reconstruction keeps the authored frame, including deliberate stretching and crop.
        picture.Bounds = new OfficeIMO.OfficeRect(OfficeLength.Points(left), OfficeLength.Points(pictureTop), OfficeLength.Points(width), OfficeLength.Points(height));
        string label = NormalizeText(item.QuerySelector(".officeimo-feature-label")?.TextContent);
        string alt = NormalizeText(image.GetAttribute("alt"));
        if (label.Length > 0) {
            picture.Name = label;
        }

        if (alt.Length > 0) {
            picture.AltText = alt;
        }

        for (IElement? parent = image.ParentElement; parent != null; parent = parent.ParentElement) {
            if (!IsElement(parent, "a")) continue;
            ApplyPictureHyperlink(picture, parent.GetAttribute("href"), result, options.NormalizedHyperlinkUrlPolicy ?? options.HyperlinkUrlPolicy);
            break;
        }

        ApplyPictureTransforms(item, picture, budget, result);
        result.Pictures++;
        imageReservation.Commit();
        fallbackTop = Math.Max(fallbackTop, pictureTop + height + 18D);
    }

    private static void ApplyPictureHyperlink(PptCore.PowerPointImage picture, string? target, HtmlToPowerPointResult result, HtmlUrlPolicy policy) {
        if (target == null || target.Trim().Length == 0) return;
        string trimmed = HtmlUrlPolicyEvaluator.ResolveUrl(target, null, policy);
        if (trimmed.Length == 0) return;
        if (Uri.TryCreate(trimmed, UriKind.Absolute, out Uri? hyperlink)) {
            picture.Hyperlink = hyperlink;
            return;
        }
        if (trimmed.StartsWith("#slide-", StringComparison.OrdinalIgnoreCase)
            && Uri.TryCreate(trimmed, UriKind.Relative, out hyperlink)) {
            try {
                picture.Hyperlink(hyperlink);
                return;
            } catch (ArgumentException) {
                // The target slide has not been created or the fragment is invalid.
            }
        }
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
            "An image hyperlink was not retained because its relative target cannot be resolved in this presentation.",
            lossKind: OfficeConversionLossKind.Omission, source: target);
    }

    private static void ImportChart(IElement item, PptCore.PowerPointSlide slide, HtmlToPowerPointResult result, HtmlImportBudget budget, ref double fallbackTop) {
        string title = NormalizeText(item.QuerySelector(".officeimo-feature-label")?.TextContent);
        ReadChartDataDimensions(item, out int seriesCount, out int categoryCount);
        string chartKind = ReadChartKind(item);
        bool isBubble =
            chartKind.Equals("Bubble", StringComparison.OrdinalIgnoreCase);
        IElement? semanticTable =
            item.QuerySelector("table.officeimo-chart-data");
        bool hasSemanticTable = semanticTable != null;
        long? semanticPointCount = isBubble && semanticTable != null
            ? semanticTable.QuerySelectorAll("tbody tr")
                .Sum(row => (long)row.QuerySelectorAll("td").Length)
            : null;
        HtmlImportBudgetReservation reservation;
        string chartLimit;
        bool reserved = semanticPointCount.HasValue
            ? budget.TryReserveChartWithShape(
                seriesCount, categoryCount, semanticPointCount.Value,
                out reservation, out chartLimit)
            : budget.TryReserveChartWithShape(
                seriesCount, categoryCount,
                out reservation, out chartLimit);
        if (!reserved) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                "Chart inventory item '" + title + "' was omitted because the shared chart limit was reached.",
                lossKind: OfficeConversionLossKind.Omission, detail: chartLimit);
            return;
        }

        using (reservation) {
            if (isBubble && !hasSemanticTable &&
                (long)seriesCount * categoryCount >
                    PptCore.PowerPointUtils.MaximumSharedChartPoints) {
                AddImportDiagnostic(result,
                    HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                    "Chart inventory item '" +
                    (title.Length == 0 ? "Imported chart" : title) +
                    "' was omitted because its bubble point count exceeded the shared chart limit.",
                    lossKind: OfficeConversionLossKind.Omission,
                    detail: "BubblePoints: Actual=" +
                        ((long)seriesCount * categoryCount)
                            .ToString(CultureInfo.InvariantCulture) +
                        "; Limit=" +
                        PptCore.PowerPointUtils.MaximumSharedChartPoints
                            .ToString(CultureInfo.InvariantCulture));
                return;
            }
            bool restoredFromSemanticData = TryReadChartData(
                item,
                chartKind.Equals("Scatter", StringComparison.OrdinalIgnoreCase) || isBubble,
                isBubble,
                out PptCore.PowerPointChartData? semanticData);
            if (isBubble && !restoredFromSemanticData &&
                hasSemanticTable) {
                AddImportDiagnostic(result,
                    HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Chart inventory item '" +
                    (title.Length == 0 ? "Imported chart" : title) +
                    "' contained invalid semantic bubble data and was not imported.",
                    lossKind: OfficeConversionLossKind.Omission);
                return;
            }
            uint bubbleScale = 100U;
            OfficeChartBubbleSizeMode bubbleSizeMode = OfficeChartBubbleSizeMode.Area;
            if (isBubble && !TryReadBubbleSizing(item, out bubbleScale,
                    out bubbleSizeMode)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Chart inventory item '" +
                    (title.Length == 0 ? "Imported chart" : title) +
                    "' contained invalid bubble sizing metadata and was not imported.",
                    lossKind: OfficeConversionLossKind.Omission);
                return;
            }
            bool showLegend = true;
            bool isRadial = chartKind.Equals("Pie", StringComparison.OrdinalIgnoreCase) || chartKind.Equals("Doughnut", StringComparison.OrdinalIgnoreCase);
            OfficeChartRadialLayout radialLayout = OfficeChartRadialLayout.Default;
            if (isRadial && !OfficeHtmlChartRadialLayout.TryRead(item, out radialLayout)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Chart inventory item contained invalid radial geometry and was not imported.",
                    lossKind: OfficeConversionLossKind.Omission);
                return;
            }
            OfficeChartLegendPosition legendPosition =
                OfficeChartLegendPosition.Bottom;
            bool overlayLegend = false;
            if (isBubble && !TryReadBubbleLegend(
                    item, out showLegend, out legendPosition,
                    out overlayLegend)) {
                AddImportDiagnostic(result,
                    HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Chart inventory item '" +
                    (title.Length == 0 ? "Imported chart" : title) +
                    "' contained invalid bubble legend metadata and was not imported.",
                    lossKind: OfficeConversionLossKind.Omission);
                return;
            }
            PptCore.PowerPointChartData data = semanticData ??
                (isBubble
                    ? CreatePlaceholderBubbleChartDataFromInventory(item)
                    : CreatePlaceholderChartDataFromInventory(item));
            if (isBubble) {
                long bubblePointCount = data.Series.Sum(series =>
                    (long)series.Values.Count);
                if (bubblePointCount >
                    PptCore.PowerPointUtils.MaximumSharedChartPoints) {
                    AddImportDiagnostic(result,
                        HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                        "Chart inventory item '" +
                        (title.Length == 0 ? "Imported chart" : title) +
                        "' was omitted because its bubble point count exceeded the shared chart limit.",
                        lossKind: OfficeConversionLossKind.Omission,
                        detail: "BubblePoints: Actual=" +
                            bubblePointCount.ToString(CultureInfo.InvariantCulture) +
                            "; Limit=" +
                            PptCore.PowerPointUtils.MaximumSharedChartPoints
                                .ToString(CultureInfo.InvariantCulture));
                    return;
                }
            }
            ReadChartGeometry(item, 500D, fallbackTop, 320D, 180D, budget, result, out double left, out double chartTop, out double width, out double height);
            if (!TryAddChartByKind(slide, chartKind, data, left, chartTop, width, height, out PptCore.PowerPointChart? chart, out string? fallbackMessage) || chart == null) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Chart inventory item '" + (title.Length == 0 ? "Imported chart" : title) + "' used unsupported chart kind '" + chartKind + "' and was not imported.", lossKind: OfficeConversionLossKind.Omission);
                return;
            }

            reservation.Commit();
            chart.ApplyPointStyles(data);
            if (isRadial) chart.RadialLayout(radialLayout);
            if (isBubble) {
                chart.BubbleSizing(bubbleScale, bubbleSizeMode);
                if (showLegend) {
                    chart.Legend(
                        ToPowerPointLegendPosition(legendPosition),
                        overlayLegend);
                } else {
                    chart.HideLegend();
                }
            }
            chart.Title(title.Length == 0 ? "Imported chart" : title);
            ApplyShapeTransforms(item, chart, budget, result);
            result.Charts++;
            if (!string.IsNullOrWhiteSpace(fallbackMessage)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentApproximated,
                    "Chart inventory item '" + (title.Length == 0 ? "Imported chart" : title) + "' " + fallbackMessage, lossKind: OfficeConversionLossKind.Approximation);
            }

            if (!restoredFromSemanticData) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentApproximated,
                    "Chart inventory item '" + (title.Length == 0 ? "Imported chart" : title) + "' was restored as a native chart with reconstructed placeholder values; exact source chart data was not present in semantic HTML.", lossKind: OfficeConversionLossKind.Approximation);
            }

            fallbackTop = Math.Max(fallbackTop + 198D, chartTop + height + 18D);
        }
    }

    private static void ImportNotes(IElement section, PptCore.PowerPointSlide slide, HtmlToPowerPointResult result, HtmlImportBudget budget) {
        string notes = ExtractPresenterNotes(section.QuerySelector("pre.officeimo-source-markdown")?.TextContent);
        if (notes.Length == 0) {
            return;
        }

        string annotationLimit = string.Empty;
        if (!budget.IsMetadataWithinLimit(notes, out string metadataLimit)
            || !budget.TryReserveAnnotation(out annotationLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded,
                "Presenter notes were omitted because the shared semantic metadata limit was reached.",
                lossKind: OfficeConversionLossKind.Omission,
                detail: metadataLimit.Length > 0 ? metadataLimit : annotationLimit);
            return;
        }

        slide.Notes.Text = notes;
        result.Notes++;
    }

    private static PptCore.PowerPointChartData CreatePlaceholderChartDataFromInventory(IElement item) {
        ReadChartShape(item, out int seriesCount, out int categoryCount);
        return CreatePlaceholderChartData(seriesCount, categoryCount);
    }

    private static PptCore.PowerPointChartData CreatePlaceholderBubbleChartDataFromInventory(
        IElement item) {
        ReadChartShape(item, out int seriesCount, out int categoryCount);
        seriesCount = Math.Max(1, seriesCount);
        categoryCount = Math.Max(1, categoryCount);
        string[] categories = Enumerable.Range(1, categoryCount)
            .Select(index => index.ToString(CultureInfo.InvariantCulture))
            .ToArray();
        PptCore.PowerPointChartSeries[] series =
            Enumerable.Range(1, seriesCount)
                .Select(seriesIndex => {
                    double[] xValues = Enumerable.Range(1, categoryCount)
                        .Select(index => (double)index)
                        .ToArray();
                    double[] values = xValues
                        .Select(value => value * seriesIndex)
                        .ToArray();
                    return new PptCore.PowerPointChartSeries(
                        "Series " +
                        seriesIndex.ToString(CultureInfo.InvariantCulture),
                        values, xValues) {
                        BubbleSizes = xValues
                    };
                })
                .ToArray();
        return new PptCore.PowerPointChartData(categories, series);
    }

    private static void ReadChartDataDimensions(IElement item, out int series, out int categories) {
        IElement? table = item.QuerySelector("table.officeimo-chart-data");
        if (table == null) {
            ReadChartShape(item, out series, out categories);
            return;
        }

        series = Math.Max(1, table.QuerySelectorAll("tbody tr").Length);
        int headerCategories =
            Math.Max(0, table.QuerySelectorAll("thead tr th").Length - 1);
        int widestSeries = table.QuerySelectorAll("tbody tr")
            .Select(row => row.QuerySelectorAll("td").Length)
            .DefaultIfEmpty(0)
            .Max();
        categories = Math.Max(1, Math.Max(headerCategories, widestSeries));
    }

    private static PptCore.PowerPointChartData CreatePlaceholderChartData(int seriesCount, int categoryCount) {
        seriesCount = Math.Max(1, seriesCount);
        categoryCount = Math.Max(1, categoryCount);
        string[] categories = Enumerable.Range(1, categoryCount)
            .Select(index => "C" + index.ToString(CultureInfo.InvariantCulture))
            .ToArray();
        PptCore.PowerPointChartSeries[] series = Enumerable.Range(1, seriesCount)
            .Select(seriesIndex => new PptCore.PowerPointChartSeries(
                "Series " + seriesIndex.ToString(CultureInfo.InvariantCulture),
                Enumerable.Range(1, categoryCount).Select(categoryIndex => (double)(seriesIndex * categoryIndex)).ToArray()))
            .ToArray();
        return new PptCore.PowerPointChartData(categories, series);
    }

    private static bool TryReadChartData(IElement item, bool allowXValues, bool allowBubbleSizes,
        out PptCore.PowerPointChartData? data) {
        data = null;
        IElement? table = item.QuerySelector("table.officeimo-chart-data");
        if (table == null) {
            return false;
        }

        List<string> categories = table.QuerySelectorAll("thead tr th")
            .Skip(1)
            .Select(header => PreserveText(header.TextContent))
            .ToList();
        if (categories.Count == 0) {
            return false;
        }

        var series = new List<PptCore.PowerPointChartSeries>();
        foreach (IElement row in table.QuerySelectorAll("tbody tr")) {
            string name = PreserveText(row.QuerySelector("th")?.TextContent);
            if (name.Length == 0) {
                name = "Series " + (series.Count + 1).ToString(CultureInfo.InvariantCulture);
            }
            bool showInLegend = !string.Equals(
                row.GetAttribute("data-officeimo-show-in-legend"), "false",
                StringComparison.OrdinalIgnoreCase);
            OfficeColor? seriesColor = null;
            string? rawSeriesColor =
                row.GetAttribute("data-officeimo-series-color");
            if (rawSeriesColor != null) {
                if (!OfficeColor.TryParse(rawSeriesColor,
                        out OfficeColor parsedSeriesColor)) {
                    return false;
                }
                seriesColor = parsedSeriesColor;
            }
            OfficeColor? outlineColor = null;
            string? rawOutlineColor =
                row.GetAttribute("data-officeimo-outline-color");
            if (rawOutlineColor != null) {
                if (!OfficeColor.TryParse(rawOutlineColor,
                        out OfficeColor parsedOutlineColor)) {
                    return false;
                }
                outlineColor = parsedOutlineColor;
            }
            double? outlineWidth = null;
            string? rawOutlineWidth =
                row.GetAttribute("data-officeimo-outline-width");
            if (rawOutlineWidth != null) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawOutlineWidth, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedOutlineWidth) ||
                    double.IsNaN(parsedOutlineWidth) ||
                    double.IsInfinity(parsedOutlineWidth) ||
                    parsedOutlineWidth <= 0D || parsedOutlineWidth > 1584D ||
                    OfficeLength.Points(parsedOutlineWidth) == OfficeLength.Zero) {
                    return false;
                }
                outlineWidth = parsedOutlineWidth;
            }
            bool showOutline = !string.Equals(
                row.GetAttribute("data-officeimo-show-outline"), "false",
                StringComparison.OrdinalIgnoreCase);

            List<IElement> valueCells = row.QuerySelectorAll("td").ToList();
            var values = new double[valueCells.Count];
            var xValues = new double[valueCells.Count];
            var bubbleSizes = new double[valueCells.Count];
            var pointColors = new OfficeColor?[valueCells.Count];
            var pointStyles = new OfficeChartPointStyle?[valueCells.Count];
            bool hasPointStyles = false;
            bool hasPointColors = false;
            bool hasXValues = valueCells.Any(cell => cell.GetAttribute("data-officeimo-x") != null);
            bool hasBubbleSizes = valueCells.Any(
                cell => cell.GetAttribute("data-officeimo-bubble-size") != null);
            if (hasXValues && !allowXValues) {
                return false;
            }
            if (hasBubbleSizes != allowBubbleSizes) {
                return false;
            }
            if (hasBubbleSizes && !hasXValues) {
                return false;
            }

            for (int i = 0; i < valueCells.Count; i++) {
                IElement cell = valueCells[i];
                if (!PowerPointHtmlChartPointStyleCodec.TryRead(cell, out pointStyles[i])) return false;
                hasPointStyles |= pointStyles[i] != null;
                if (!hasBubbleSizes && cell.GetAttribute("data-officeimo-point-color") is string rawCategoryPointColor) {
                    if (!OfficeColor.TryParse(rawCategoryPointColor, out OfficeColor parsedCategoryPointColor)) return false;
                    pointColors[i] = parsedCategoryPointColor;
                    hasPointColors = true;
                }
                string text = OfficeHtmlChartValue.Read(cell) ?? PreserveText(cell.TextContent);
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out values[i])
                    || double.IsNaN(values[i]) || double.IsInfinity(values[i])) {
                    return false;
                }

                if (hasXValues) {
                    string? rawXValue = cell.GetAttribute("data-officeimo-x");
                    if (rawXValue == null
                        || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawXValue, NumberStyles.Float, CultureInfo.InvariantCulture, out xValues[i])
                        || double.IsNaN(xValues[i]) || double.IsInfinity(xValues[i])) {
                        return false;
                    }
                }
                if (hasBubbleSizes) {
                    string? rawBubbleSize = cell.GetAttribute("data-officeimo-bubble-size");
                    if (rawBubbleSize == null
                        || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawBubbleSize, NumberStyles.Float, CultureInfo.InvariantCulture, out bubbleSizes[i])
                        || double.IsNaN(bubbleSizes[i]) || double.IsInfinity(bubbleSizes[i])
                        || bubbleSizes[i] < 0D) {
                        return false;
                    }
                    string? rawPointColor =
                        cell.GetAttribute("data-officeimo-point-color");
                    if (rawPointColor != null) {
                        if (!OfficeColor.TryParse(rawPointColor,
                                out OfficeColor parsedPointColor)) {
                            return false;
                        }
                        pointColors[i] = parsedPointColor;
                        hasPointColors = true;
                    }
                }
            }

            if (!hasXValues && values.Length != categories.Count) {
                return false;
            }

            series.Add(hasBubbleSizes
                ? new PptCore.PowerPointChartSeries(
                    name,
                    values,
                    xValues,
                    PptCore.PowerPointChartSnapshotKind.Bubble,
                    seriesColor,
                    outlineWidth) {
                    BubbleSizes = bubbleSizes,
                    PointColors = hasPointColors ? pointColors : null,
                    PointStyles = hasPointStyles ? pointStyles : null,
                    StrokeColor = outlineColor,
                    ShowStroke = showOutline,
                    ShowInLegend = showInLegend
                }
                : hasXValues
                ? new PptCore.PowerPointChartSeries(
                    name,
                    values,
                    xValues,
                    PptCore.PowerPointChartSnapshotKind.Scatter) {
                    PointColors = hasPointColors ? pointColors : null,
                    PointStyles = hasPointStyles ? pointStyles : null,
                    ShowInLegend = showInLegend
                }
                : new PptCore.PowerPointChartSeries(name, values) {
                    PointColors = hasPointColors ? pointColors : null,
                    PointStyles = hasPointStyles ? pointStyles : null,
                    ShowInLegend = showInLegend
                });
        }

        if (series.Count == 0) {
            return false;
        }

        data = new PptCore.PowerPointChartData(categories, series);
        return true;
    }

    private static void ReadChartShape(IElement item, out int seriesCount, out int categoryCount) {
        seriesCount = 1;
        categoryCount = 3;
        string meta = string.Join(" ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        TryReadMetaInt(meta, "Series:", ref seriesCount);
        TryReadMetaInt(meta, "Categories:", ref categoryCount);
    }

    private static void TryReadMetaInt(string meta, string marker, ref int value) {
        int index = meta.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (index < 0) {
            return;
        }

        string text = meta.Substring(index + marker.Length).Split(';')[0].Trim();
        if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed > 0) {
            value = parsed;
        }
    }

    private static void ReadPictureSize(IElement item, HtmlImportBudget budget, HtmlToPowerPointResult result, out double width, out double height) {
        width = 72D;
        height = 72D;
        string meta = string.Join("; ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        const string marker = "Size:";
        int index = meta.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (index >= 0) {
            string text = meta.Substring(index + marker.Length).Split(';')[0].Trim();
            string[] parts = text.Replace("pt", string.Empty).Split('x');
            if (parts.Length == 2) {
                _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out width);
                _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out height);
            }
        }

        if (TryReadDoubleAttribute(item, "data-officeimo-width", out double attributeWidth)) width = attributeWidth;
        if (TryReadDoubleAttribute(item, "data-officeimo-height", out double attributeHeight)) height = attributeHeight;
        width = NormalizeGeometry(width, 72D, 1D, budget, result, "picture width");
        height = NormalizeGeometry(height, 72D, 1D, budget, result, "picture height");
    }

    private static void ReadPicturePosition(IElement item, double fallbackLeft, double fallbackTop, HtmlImportBudget budget, HtmlToPowerPointResult result, out double left, out double top) {
        left = fallbackLeft;
        top = fallbackTop;
        string meta = string.Join("; ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        const string marker = "Position:";
        int index = meta.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (index >= 0) {
            string text = meta.Substring(index + marker.Length).Split(';')[0].Trim();
            string[] parts = text.Replace("pt", string.Empty).Split(',');
            if (parts.Length == 2) {
                _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out left);
                _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out top);
            }
        }

        if (TryReadDoubleAttribute(item, "data-officeimo-left", out double attributeLeft)) left = attributeLeft;
        if (TryReadDoubleAttribute(item, "data-officeimo-top", out double attributeTop)) top = attributeTop;
        left = NormalizeGeometry(left, fallbackLeft, -budget.Limits.MaxAbsoluteGeometry, budget, result, "picture left");
        top = NormalizeGeometry(top, fallbackTop, -budget.Limits.MaxAbsoluteGeometry, budget, result, "picture top");
    }

    private static void ApplyPictureTransforms(IElement item, PptCore.PowerPointImage picture, HtmlImportBudget budget, HtmlToPowerPointResult result) {
        ApplyShapeTransforms(item, picture, budget, result);

        double left = ReadOptionalDoubleAttribute(item, "data-officeimo-crop-left") ?? 0D;
        double top = ReadOptionalDoubleAttribute(item, "data-officeimo-crop-top") ?? 0D;
        double right = ReadOptionalDoubleAttribute(item, "data-officeimo-crop-right") ?? 0D;
        double bottom = ReadOptionalDoubleAttribute(item, "data-officeimo-crop-bottom") ?? 0D;
        left = NormalizeRange(left, 0D, 0D, 1D, budget, result, "picture crop left");
        top = NormalizeRange(top, 0D, 0D, 1D, budget, result, "picture crop top");
        right = NormalizeRange(right, 0D, 0D, 1D, budget, result, "picture crop right");
        bottom = NormalizeRange(bottom, 0D, 0D, 1D, budget, result, "picture crop bottom");
        NormalizeCropPair(ref left, ref right, result, "horizontal");
        NormalizeCropPair(ref top, ref bottom, result, "vertical");
        if (left > 0D || top > 0D || right > 0D || bottom > 0D) {
            picture.CropPercent(left * 100D, top * 100D, right * 100D, bottom * 100D);
        }
    }

    private static void NormalizeCropPair(
        ref double first,
        ref double second,
        HtmlToPowerPointResult result,
        string axis) {
        if (first + second < 1D) return;
        first = 0D;
        second = 0D;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid picture " + axis + " crop metadata used the zero fallback.",
            lossKind: OfficeConversionLossKind.Approximation,
            source: "picture crop " + axis);
    }

    private static void ApplyShapeTransforms(IElement item, PptCore.PowerPointShape shape, HtmlImportBudget budget, HtmlToPowerPointResult result) {
        if (TryReadDoubleAttribute(item, "data-officeimo-rotation", out double rotation)) {
            shape.Rotation = NormalizeGeometry(rotation, 0D, -budget.Limits.MaxAbsoluteGeometry, budget, result, "shape rotation");
        }

        if (TryReadBoolAttribute(item, "data-officeimo-flip-horizontal", out bool horizontalFlip)) {
            shape.HorizontalFlip = horizontalFlip;
        }

        if (TryReadBoolAttribute(item, "data-officeimo-flip-vertical", out bool verticalFlip)) {
            shape.VerticalFlip = verticalFlip;
        }

        if (IsTrueAttribute(item.GetAttribute("data-officeimo-hidden"))) {
            shape.Hidden = true;
        }
    }

    private static int? ReadOptionalIntAttribute(IElement item, string name) =>
        TryReadIntAttribute(item, name, out int value) ? value : null;

    private static bool TryReadIntAttribute(IElement item, string name, out int value) {
        value = 0;
        string? raw = item.GetAttribute(name);
        return !string.IsNullOrWhiteSpace(raw)
            && int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
    }

    private static double? ReadOptionalDoubleAttribute(IElement item, string name) =>
        TryReadDoubleAttribute(item, name, out double value) ? value : null;

    private static bool TryReadDoubleAttribute(IElement item, string name, out double value) {
        value = 0D;
        string? raw = item.GetAttribute(name);
        return !string.IsNullOrWhiteSpace(raw)
            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
    }

    private static bool TryReadBoolAttribute(IElement item, string name, out bool value) {
        value = false;
        string? raw = item.GetAttribute(name);
        if (string.IsNullOrWhiteSpace(raw)) {
            return false;
        }

        if (raw!.Equals("1", StringComparison.Ordinal) || raw.Equals("true", StringComparison.OrdinalIgnoreCase)) {
            value = true;
            return true;
        }

        if (raw.Equals("0", StringComparison.Ordinal) || raw.Equals("false", StringComparison.OrdinalIgnoreCase)) {
            value = false;
            return true;
        }

        return false;
    }

    private static void ReadChartGeometry(IElement item, double fallbackLeft, double fallbackTop, double fallbackWidth, double fallbackHeight, HtmlImportBudget budget, HtmlToPowerPointResult result, out double left, out double top, out double width, out double height) {
        ReadPicturePosition(item, fallbackLeft, fallbackTop, budget, result, out left, out top);
        width = fallbackWidth;
        height = fallbackHeight;
        string meta = string.Join("; ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        const string marker = "Size:";
        int index = meta.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (index >= 0) {
            string text = meta.Substring(index + marker.Length).Split(';')[0].Trim();
            string[] parts = text.Replace("pt", string.Empty).Split('x');
            if (parts.Length == 2) {
                _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out width);
                _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out height);
            }
        }

        if (TryReadDoubleAttribute(item, "data-officeimo-width", out double attributeWidth)) width = attributeWidth;
        if (TryReadDoubleAttribute(item, "data-officeimo-height", out double attributeHeight)) height = attributeHeight;
        width = NormalizeGeometry(width, fallbackWidth, 1D, budget, result, "chart width");
        height = NormalizeGeometry(height, fallbackHeight, 1D, budget, result, "chart height");
    }

    private static double NormalizeGeometry(double value, double fallback, double minimum, HtmlImportBudget budget, HtmlToPowerPointResult result, string source) {
        if (budget.TryNormalizeGeometry(value, fallback, minimum, out double normalized)) return normalized;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid or out-of-range " + source + " metadata used its safe fallback.",
            lossKind: OfficeConversionLossKind.Approximation, source: source);
        return normalized;
    }

    private static double NormalizeRange(double value, double fallback, double minimum, double maximum, HtmlImportBudget budget, HtmlToPowerPointResult result, string source) {
        if (budget.TryNormalizeRange(value, fallback, minimum, maximum, out double normalized)) return normalized;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid or out-of-range " + source + " metadata used its safe fallback.",
            lossKind: OfficeConversionLossKind.Approximation, source: source);
        return normalized;
    }

    private static string ExtractPresenterNotes(string? markdown) {
        if (string.IsNullOrWhiteSpace(markdown)) {
            return string.Empty;
        }

        string normalized = markdown!.Replace("\r\n", "\n").Replace('\r', '\n');
        int marker = FindPresenterNotesMarker(normalized);
        if (marker < 0) {
            return string.Empty;
        }

        string tail = normalized.Substring(marker + "### Notes".Length);
        return tail.Trim('\n').Replace("\n", Environment.NewLine);
    }

    private static int FindPresenterNotesMarker(string normalizedMarkdown) {
        int lastMarker = -1;
        int lineStart = 0;
        while (lineStart <= normalizedMarkdown.Length) {
            int lineEnd = normalizedMarkdown.IndexOf('\n', lineStart);
            if (lineEnd < 0) lineEnd = normalizedMarkdown.Length;
            int contentStart = lineStart;
            int contentEnd = lineEnd;
            while (contentStart < contentEnd && char.IsWhiteSpace(normalizedMarkdown[contentStart])) contentStart++;
            while (contentEnd > contentStart && char.IsWhiteSpace(normalizedMarkdown[contentEnd - 1])) contentEnd--;
            const string markerText = "### Notes";
            if (contentEnd - contentStart == markerText.Length &&
                string.Compare(normalizedMarkdown, contentStart, markerText, 0, markerText.Length, StringComparison.OrdinalIgnoreCase) == 0) {
                lastMarker = contentStart;
            }
            if (lineEnd == normalizedMarkdown.Length) break;
            lineStart = lineEnd + 1;
        }
        return lastMarker;
    }

    private static bool TryAddChartByKind(PptCore.PowerPointSlide slide, string chartKind, PptCore.PowerPointChartData data, double left, double top, double width, double height, out PptCore.PowerPointChart? chart, out string? fallbackMessage) {
        chart = null;
        fallbackMessage = null;
        if (chartKind.Equals("ClusteredColumn", StringComparison.OrdinalIgnoreCase) ||
            chartKind.Equals("ColumnClustered", StringComparison.OrdinalIgnoreCase)) {
            chart = slide.AddChartPoints(data, left, top, width, height);
            return true;
        }

        if (chartKind.Equals("Line", StringComparison.OrdinalIgnoreCase) ||
            chartKind.Equals("StackedLine", StringComparison.OrdinalIgnoreCase) ||
            chartKind.Equals("StackedLine100", StringComparison.OrdinalIgnoreCase)) {
            chart = slide.AddLineChartPoints(data, left, top, width, height);
            if (chartKind.Equals("StackedLine", StringComparison.OrdinalIgnoreCase)) {
                chart.LineChartGrouping(PptCore.PowerPointChartGrouping.Stacked);
            } else if (chartKind.Equals("StackedLine100", StringComparison.OrdinalIgnoreCase)) {
                chart.LineChartGrouping(PptCore.PowerPointChartGrouping.PercentStacked);
            }

            return true;
        }

        if (chartKind.Equals("Pie", StringComparison.OrdinalIgnoreCase)) {
            chart = slide.AddPieChartPoints(data, left, top, width, height);
            return true;
        }

        if (chartKind.Equals("Doughnut", StringComparison.OrdinalIgnoreCase)) {
            chart = slide.AddDoughnutChartPoints(data, left, top, width, height);
            return true;
        }

        if (chartKind.Equals("Scatter", StringComparison.OrdinalIgnoreCase)) {
            if (!TryCreateScatterChartData(data, out PptCore.PowerPointScatterChartData? scatterData) || scatterData == null) {
                return false;
            }

            chart = slide.AddScatterChartPoints(scatterData, left, top, width, height);
            return true;
        }

        if (chartKind.Equals("Bubble", StringComparison.OrdinalIgnoreCase)) {
            if (!TryCreateBubbleChartData(data, out OfficeChartData? bubbleData) ||
                bubbleData == null) {
                return false;
            }

            chart = slide.AddChart(OfficeChartType.Bubble, bubbleData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(left), Top = global::OfficeIMO.OfficeLength.Points(top), Width = global::OfficeIMO.OfficeLength.Points(width), Height = global::OfficeIMO.OfficeLength.Points(height) });
            return true;
        }

        if (CanImportAsClusteredColumnFallback(chartKind)) {
            chart = slide.AddChartPoints(data, left, top, width, height);
            fallbackMessage = "used chart kind '" + chartKind + "' and was imported as a clustered column fallback.";
            return true;
        }

        return false;
    }

    private static bool CanImportAsClusteredColumnFallback(string chartKind) =>
        chartKind.Equals("ClusteredBar", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("StackedColumn", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("StackedColumn100", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("StackedBar", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("StackedBar100", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("Area", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("StackedArea", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("StackedArea100", StringComparison.OrdinalIgnoreCase) ||
        chartKind.Equals("Radar", StringComparison.OrdinalIgnoreCase);

    private static bool TryCreateScatterChartData(PptCore.PowerPointChartData data, out PptCore.PowerPointScatterChartData? scatterData) {
        scatterData = null;
        var series = new List<PptCore.PowerPointScatterChartSeries>();
        foreach (PptCore.PowerPointChartSeries item in data.Series) {
            if (item.XValues == null || item.XValues.Count != item.Values.Count) {
                return false;
            }

            series.Add(new PptCore.PowerPointScatterChartSeries(item.Name, item.XValues, item.Values));
        }

        if (series.Count == 0) {
            return false;
        }

        scatterData = new PptCore.PowerPointScatterChartData(series);
        return true;
    }

    private static string ReadChartKind(IElement item) {
        string meta = string.Join(" ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        const string marker = "Type:";
        int index = meta.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (index < 0) {
            return "ClusteredColumn";
        }

        string value = meta.Substring(index + marker.Length).Split(';')[0].Trim();
        return value.Length == 0 ? "ClusteredColumn" : value;
    }

    private static bool TryGetImagePartType(string mediaType, out OfficeImageFormat imagePartType) {
        if (mediaType.Equals("image/jpeg", StringComparison.OrdinalIgnoreCase) || mediaType.Equals("image/jpg", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Jpeg;
            return true;
        }

        if (mediaType.Equals("image/gif", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Gif;
            return true;
        }

        if (mediaType.Equals("image/bmp", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Bmp;
            return true;
        }

        if (mediaType.Equals("image/tiff", StringComparison.OrdinalIgnoreCase) || mediaType.Equals("image/tif", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Tiff;
            return true;
        }

        if (mediaType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Svg;
            return true;
        }

        if (mediaType.Equals("image/x-emf", StringComparison.OrdinalIgnoreCase) || mediaType.Equals("image/emf", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Emf;
            return true;
        }

        if (mediaType.Equals("image/x-wmf", StringComparison.OrdinalIgnoreCase) || mediaType.Equals("image/wmf", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Wmf;
            return true;
        }

        if (mediaType.Equals("image/x-icon", StringComparison.OrdinalIgnoreCase) ||
            mediaType.Equals("image/vnd.microsoft.icon", StringComparison.OrdinalIgnoreCase) ||
            mediaType.Equals("image/ico", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Icon;
            return true;
        }

        if (mediaType.Equals("image/x-pcx", StringComparison.OrdinalIgnoreCase) || mediaType.Equals("image/pcx", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Pcx;
            return true;
        }

        if (mediaType.Equals("image/png", StringComparison.OrdinalIgnoreCase) || mediaType.Equals("image/x-png", StringComparison.OrdinalIgnoreCase)) {
            imagePartType = OfficeImageFormat.Png;
            return true;
        }

        imagePartType = OfficeImageFormat.Png;
        return false;
    }

    private static bool IsElement(IElement element, string name) =>
        string.Equals(element.LocalName, name, StringComparison.OrdinalIgnoreCase);

    private static string NormalizeText(string? text) =>
        string.IsNullOrWhiteSpace(text) ? string.Empty : string.Join(" ", text!.Split((char[]?)null!, StringSplitOptions.RemoveEmptyEntries));

    private static string PreserveText(string? text) =>
        string.IsNullOrWhiteSpace(text) ? string.Empty : text!.Trim();

}

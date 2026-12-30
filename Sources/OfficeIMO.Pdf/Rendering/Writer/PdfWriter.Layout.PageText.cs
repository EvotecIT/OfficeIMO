using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static string BuildFooter(PdfCreateOptions opts, int variantPage, int page, int pages, int documentPages, PdfStandardFont footerFont, string footerFontResource, System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources, System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources) {
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs;
        var footerSegments = opts.GetFooterSegmentsForPage(variantPage);
        var footerZones = opts.GetFooterZonesForPage(variantPage);
        var footerZoneSegments = opts.GetFooterZoneSegmentsForPage(variantPage);
        if (footerZoneSegments?.HasContent == true) {
            return BuildPageTextSegmentZones(opts, footerZoneSegments, variantPage, page, pages, documentPages, footerFont, fontResources, namedFontResources, opts.FooterFontSize.ToPoints(), opts.EffectiveFooterTextColor, isHeader: false);
        } else if (HasPageTextZones(footerZones)) {
            return BuildPageTextZones(opts, footerZones, variantPage, page, pages, documentPages, footerFont, fontResources, namedFontResources, opts.FooterFontSize.ToPoints(), opts.EffectiveFooterTextColor, isHeader: false);
        } else if (footerSegments != null && footerSegments.Count > 0) {
            runs = BuildPageTextRunsFromSegments(footerSegments, page, pages, documentPages, footerFont, opts.FooterFontSize.ToPoints(), opts.EffectiveFooterTextColor, opts, opts.FooterFontFamily);
        } else {
            string text = FormatPageText(opts.GetFooterFormatForPage(variantPage), page, pages, documentPages, opts.PageNumberStyle);
            runs = BuildPageTextRuns(text, footerFont, opts.FooterFontSize.ToPoints(), opts.EffectiveFooterTextColor, opts, opts.FooterFontFamily);
        }
        PageTextZoneLayout layout = LayoutPageText(opts, runs, opts.FooterAlign, variantPage, footerFont, opts.FooterFontSize.ToPoints(), isHeader: false);
        var sb = new StringBuilder();
        AppendPageTextRuns(sb, layout.Runs, footerFont, footerFontResource, fontResources, namedFontResources, opts.FooterFontSize.ToPoints(), opts.EffectiveFooterTextColor, layout.X, layout.Baseline, opts, layout.TextWidth, layout.Align);
        return sb.ToString();
    }

    private static string BuildHeader(PdfCreateOptions opts, int variantPage, int page, int pages, int documentPages, PdfStandardFont headerFont, string headerFontResource, System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources, System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources) {
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs;
        var headerSegments = opts.GetHeaderSegmentsForPage(variantPage);
        var headerZones = opts.GetHeaderZonesForPage(variantPage);
        var headerZoneSegments = opts.GetHeaderZoneSegmentsForPage(variantPage);
        if (headerZoneSegments?.HasContent == true) {
            return BuildPageTextSegmentZones(opts, headerZoneSegments, variantPage, page, pages, documentPages, headerFont, fontResources, namedFontResources, opts.HeaderFontSize.ToPoints(), opts.HeaderTextColor, isHeader: true);
        } else if (HasPageTextZones(headerZones)) {
            return BuildPageTextZones(opts, headerZones, variantPage, page, pages, documentPages, headerFont, fontResources, namedFontResources, opts.HeaderFontSize.ToPoints(), opts.HeaderTextColor, isHeader: true);
        } else if (headerSegments != null && headerSegments.Count > 0) {
            runs = BuildPageTextRunsFromSegments(headerSegments, page, pages, documentPages, headerFont, opts.HeaderFontSize.ToPoints(), opts.HeaderTextColor, opts, opts.HeaderFontFamily);
        } else {
            string text = FormatPageText(opts.GetHeaderFormatForPage(variantPage), page, pages, documentPages, opts.PageNumberStyle);
            runs = BuildPageTextRuns(text, headerFont, opts.HeaderFontSize.ToPoints(), opts.HeaderTextColor, opts, opts.HeaderFontFamily);
        }

        PageTextZoneLayout layout = LayoutPageText(opts, runs, opts.HeaderAlign, variantPage, headerFont, opts.HeaderFontSize.ToPoints(), isHeader: true);
        var sb = new StringBuilder();
        AppendPageTextRuns(sb, layout.Runs, headerFont, headerFontResource, fontResources, namedFontResources, opts.HeaderFontSize.ToPoints(), opts.HeaderTextColor, layout.X, layout.Baseline, opts, layout.TextWidth, layout.Align);
        return sb.ToString();
    }

    private static void EnsurePageTextFontResources(
        PdfCreateOptions opts,
        int variantPage,
        int page,
        int pages,
        int documentPages,
        PdfStandardFont font,
        double fontSize,
        bool isHeader,
        Func<PdfStandardFont, string, string> ensureFontResource,
        Action<PdfNamedFontFace> ensureNamedFontResource) {
        string? fontFamily = isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily;
        PdfPageTextZoneSegments? zoneSegments = isHeader ? opts.GetHeaderZoneSegmentsForPage(variantPage) : opts.GetFooterZoneSegmentsForPage(variantPage);
        if (zoneSegments?.HasContent == true) {
            EnsurePageTextZoneSegmentFontResources(opts, zoneSegments, page, pages, documentPages, font, fontSize, fontFamily, ensureFontResource, ensureNamedFontResource);
            return;
        }
        var zones = isHeader ? opts.GetHeaderZonesForPage(variantPage) : opts.GetFooterZonesForPage(variantPage);
        if (HasPageTextZones(zones)) {
            EnsurePageTextZoneFontResources(opts, zones, page, pages, documentPages, font, fontSize, fontFamily, ensureFontResource, ensureNamedFontResource);
            return;
        }

        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs;
        var segments = isHeader ? opts.GetHeaderSegmentsForPage(variantPage) : opts.GetFooterSegmentsForPage(variantPage);
        if (segments != null && segments.Count > 0) {
            runs = BuildPageTextRunsFromSegments(segments, page, pages, documentPages, font, fontSize, color: null, opts, fontFamily);
        } else {
            string text = FormatPageText(isHeader ? opts.GetHeaderFormatForPage(variantPage) : opts.GetFooterFormatForPage(variantPage), page, pages, documentPages, opts.PageNumberStyle);
            runs = BuildPageTextRuns(text, font, fontSize, color: null, opts, fontFamily);
        }

        EnsurePageTextRunFontResources(runs, font, opts, ensureFontResource, ensureNamedFontResource);
    }

    private static void EnsurePageTextZoneFontResources(
        PdfCreateOptions opts,
        (string? Left, string? Center, string? Right) zones,
        int page,
        int pages,
        int documentPages,
        PdfStandardFont font,
        double fontSize,
        string? fontFamily,
        Func<PdfStandardFont, string, string> ensureFontResource,
        Action<PdfNamedFontFace> ensureNamedFontResource) {
        if (!string.IsNullOrEmpty(zones.Left)) {
            EnsurePageTextRunFontResources(BuildPageTextRuns(FormatPageText(zones.Left!, page, pages, documentPages, opts.PageNumberStyle), font, fontSize, color: null, opts, fontFamily), font, opts, ensureFontResource, ensureNamedFontResource);
        }

        if (!string.IsNullOrEmpty(zones.Center)) {
            EnsurePageTextRunFontResources(BuildPageTextRuns(FormatPageText(zones.Center!, page, pages, documentPages, opts.PageNumberStyle), font, fontSize, color: null, opts, fontFamily), font, opts, ensureFontResource, ensureNamedFontResource);
        }

        if (!string.IsNullOrEmpty(zones.Right)) {
            EnsurePageTextRunFontResources(BuildPageTextRuns(FormatPageText(zones.Right!, page, pages, documentPages, opts.PageNumberStyle), font, fontSize, color: null, opts, fontFamily), font, opts, ensureFontResource, ensureNamedFontResource);
        }
    }

    private static void EnsurePageTextZoneSegmentFontResources(
        PdfCreateOptions opts,
        PdfPageTextZoneSegments zones,
        int page,
        int pages,
        int documentPages,
        PdfStandardFont font,
        double fontSize,
        string? fontFamily,
        Func<PdfStandardFont, string, string> ensureFontResource,
        Action<PdfNamedFontFace> ensureNamedFontResource) {
        foreach (System.Collections.Generic.IReadOnlyList<PdfFooterSegment>? segments in new[] { zones.Left, zones.Center, zones.Right }) {
            if (segments == null || segments.Count == 0) continue;
            EnsurePageTextRunFontResources(
                BuildPageTextRunsFromSegments(segments, page, pages, documentPages, font, fontSize, color: null, opts, fontFamily),
                font, opts, ensureFontResource, ensureNamedFontResource);
        }
    }

    private static void EnsurePageTextRunFontResources(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, PdfStandardFont baseFont, PdfCreateOptions opts, Func<PdfStandardFont, string, string> ensureFontResource, Action<PdfNamedFontFace> ensureNamedFontResource) {
        PdfStandardFont normalFont = ChooseNormal(opts.DefaultFont);
        foreach (PdfTextRun run in runs) {
            PdfStandardFont runFont = ResolvePageTextRunFont(run, baseFont);
            if (opts.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace namedFont)) {
                ensureNamedFontResource(namedFont);
            } else {
                ensureFontResource(runFont, GetStandardFontResourceName(runFont, normalFont));
            }
        }
    }

    private static bool HasPageTextZones((string? Left, string? Center, string? Right) zones) =>
        !string.IsNullOrEmpty(zones.Left) ||
        !string.IsNullOrEmpty(zones.Center) ||
        !string.IsNullOrEmpty(zones.Right);

    private static string BuildPageTextZones(
        PdfCreateOptions opts,
        (string? Left, string? Center, string? Right) zones,
        int variantPage,
        int page,
        int pages,
        int documentPages,
        PdfStandardFont font,
        System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources,
        System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources,
        double fontSize,
        global::OfficeIMO.OfficeColor? color,
        bool isHeader) {
        string? fontFamily = isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily;
        System.Collections.Generic.IReadOnlyList<PdfTextRun>? Build(string? text) => string.IsNullOrEmpty(text) ? null
            : BuildPageTextRuns(FormatPageText(text!, page, pages, documentPages, opts.PageNumberStyle), font, fontSize, color, opts, fontFamily);
        return BuildPageTextZoneRuns(opts, Build(zones.Left), Build(zones.Center), Build(zones.Right), variantPage, font, fontResources, namedFontResources, fontSize, color, isHeader);
    }

    private static string BuildPageTextSegmentZones(
        PdfCreateOptions opts,
        PdfPageTextZoneSegments zones,
        int variantPage,
        int page,
        int pages,
        int documentPages,
        PdfStandardFont font,
        System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources,
        System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources,
        double fontSize,
        global::OfficeIMO.OfficeColor? color,
        bool isHeader) {
        string? fontFamily = isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily;
        System.Collections.Generic.IReadOnlyList<PdfTextRun>? Build(System.Collections.Generic.IReadOnlyList<PdfFooterSegment>? segments) => segments == null || segments.Count == 0 ? null
            : BuildPageTextRunsFromSegments(segments, page, pages, documentPages, font, fontSize, color, opts, fontFamily);
        return BuildPageTextZoneRuns(opts, Build(zones.Left), Build(zones.Center), Build(zones.Right), variantPage, font, fontResources, namedFontResources, fontSize, color, isHeader);
    }

    private static string BuildPageTextZoneRuns(
        PdfCreateOptions opts,
        System.Collections.Generic.IReadOnlyList<PdfTextRun>? left,
        System.Collections.Generic.IReadOnlyList<PdfTextRun>? center,
        System.Collections.Generic.IReadOnlyList<PdfTextRun>? right,
        int variantPage,
        PdfStandardFont font,
        System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources,
        System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources,
        double fontSize,
        global::OfficeIMO.OfficeColor? color,
        bool isHeader) {
        PdfNamedFontFace? namedFont = TryResolvePageTextNamedFont(opts, isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily, font, out PdfNamedFontFace resolvedNamedFont)
            ? resolvedNamedFont
            : null;
        string baseFontResource = ResolvePageTextFontResource(fontResources, namedFontResources, font, namedFont);
        var sb = new StringBuilder();
        Append(left, OfficeAlignment.Left);
        Append(center, OfficeAlignment.Center);
        Append(right, OfficeAlignment.Right);
        return sb.ToString();

        void Append(System.Collections.Generic.IReadOnlyList<PdfTextRun>? runs, OfficeAlignment alignment) {
            if (runs == null) return;
            PageTextZoneLayout zone = LayoutPageText(opts, runs, alignment, variantPage, font, fontSize, isHeader);
            AppendPageTextRuns(sb, zone.Runs, font, baseFontResource, fontResources, namedFontResources, fontSize, color, zone.X, zone.Baseline, opts, zone.TextWidth, zone.Align);
        }
    }

    /// <summary>Wraps and places the text of one zone, and reports what still lies outside the page.</summary>
    private static PageTextZoneLayout LayoutPageText(PdfCreateOptions opts, System.Collections.Generic.IReadOnlyList<PdfTextRun> authored, OfficeAlignment alignment,
        int variantPage, PdfStandardFont font, double fontSize, bool isHeader) {
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images = isHeader ? opts.GetHeaderImagesForPage(variantPage) : opts.GetFooterImagesForPage(variantPage);
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> shapes = isHeader ? opts.GetHeaderShapesForPage(variantPage) : opts.GetFooterShapesForPage(variantPage);
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs = WrapPageText(authored, opts, alignment, variantPage, font, fontSize, isHeader);
        double textWidth = MeasurePageTextRuns(runs, font, fontSize, opts);
        double groupWidth = CombineHeaderFooterInlineWidths(CombineHeaderFooterTextAndImages(images, alignment, textWidth, MeasureHeaderFooterImagesWidth(images, alignment)), MeasureHeaderFooterShapesWidth(shapes, alignment));
        double x = AlignHeaderFooterGroup(opts, groupWidth, alignment) + GetHeaderFooterTextOffset(images, alignment);
        double baseline = PlacePageText(authored, runs, opts, font, fontSize, isHeader);
        if (textWidth > 0D && TryGetPageTextVerticalBounds(runs, font, fontSize, opts, baseline, out double bottom, out double top))
            ReportHeaderFooterBounds(opts, isHeader ? "Header" : "Footer", "text", x, bottom, textWidth, top - bottom);
        return new PageTextZoneLayout(runs, x, baseline, textWidth, alignment);
    }

    private static void ValidateHeaderFooterGroupLayouts(
        PdfCreateOptions options,
        int variantPage,
        int page,
        int pages,
        int documentPages,
        bool isHeader) {
        const double tolerance = 0.01D;
        const double minimumGap = 2D;
        double contentLeft = options.MarginLeft.ToPoints();
        double contentRight = options.PageWidth.ToPoints() - options.MarginRight.ToPoints();
        string source = isHeader ? "Header" : "Footer";
        var layouts = new System.Collections.Generic.List<HeaderFooterGroupLayout>(3);

        foreach (OfficeAlignment alignment in new[] { OfficeAlignment.Left, OfficeAlignment.Center, OfficeAlignment.Right }) {
            if (!TryGetHeaderFooterGroupVisibleHorizontalBounds(
                    options,
                    variantPage,
                    page,
                    pages,
                    documentPages,
                    alignment,
                    isHeader,
                    out double visibleLeft,
                    out double visibleRight)) {
                continue;
            }

            var layout = new HeaderFooterGroupLayout(visibleLeft, visibleRight - visibleLeft);
            layouts.Add(layout);
            if (layout.X < contentLeft - tolerance || layout.X + layout.Width > contentRight + tolerance) {
                options.AddLayoutDiagnostic(
                    "header-footer-content-overflow",
                    source,
                    source + " zone content exceeds the page content frame and was preserved as authored.",
                    PdfLayoutDiagnosticKind.Overflow,
                    OfficeDiagnosticSeverity.Information,
                    x: layout.X,
                    width: layout.Width);
            }
        }

        var ordered = layouts.OrderBy(zone => zone.X).ToList();
        for (int i = 1; i < ordered.Count; i++) {
            var previous = ordered[i - 1];
            var current = ordered[i];
            if (previous.X + previous.Width + minimumGap > current.X + tolerance) {
                options.AddLayoutDiagnostic(
                    "header-footer-zone-overlap",
                    source,
                    source + " zones overlap and were preserved as authored.",
                    PdfLayoutDiagnosticKind.Overflow,
                    OfficeDiagnosticSeverity.Information);
            }
        }
    }

    private static bool TryGetHeaderFooterGroupVisibleHorizontalBounds(
        PdfCreateOptions options,
        int variantPage,
        int page,
        int pages,
        int documentPages,
        OfficeAlignment alignment,
        bool isHeader,
        out double visibleLeft,
        out double visibleRight) {
        double textWidth = MeasureHeaderFooterTextWidth(options, variantPage, page, pages, documentPages, alignment, isHeader);
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images = isHeader
            ? options.GetHeaderImagesForPage(variantPage)
            : options.GetFooterImagesForPage(variantPage);
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> shapes = isHeader
            ? options.GetHeaderShapesForPage(variantPage)
            : options.GetFooterShapesForPage(variantPage);
        double imagesWidth = MeasureHeaderFooterImagesWidth(images, alignment);
        double shapesWidth = MeasureHeaderFooterShapesWidth(shapes, alignment);
        double leadingWidth = CombineHeaderFooterTextAndImages(images, alignment, textWidth, imagesWidth);
        double groupWidth = CombineHeaderFooterInlineWidths(leadingWidth, shapesWidth);
        double groupX = AlignHeaderFooterGroup(options, groupWidth, alignment);
        visibleLeft = double.PositiveInfinity;
        visibleRight = double.NegativeInfinity;

        if (textWidth > 0D) {
            double textX = groupX + GetHeaderFooterTextOffset(images, alignment);
            IncludeHorizontalBounds(textX, textX + textWidth, ref visibleLeft, ref visibleRight);
        }

        double imageConsumedWidth = 0D;
        foreach (PdfHeaderFooterImage image in images) {
            if (image.Alignment != alignment) {
                continue;
            }

            double imageX = groupX + GetHeaderFooterImagesOffset(images, alignment, textWidth) + imageConsumedWidth;
            double imageBottomY = isHeader
                ? options.PageHeight.ToPoints() - options.MarginTop.ToPoints() + options.HeaderOffsetY.ToPoints() - image.Height.ToPoints()
                : options.MarginBottom.ToPoints() - options.FooterOffsetY.ToPoints();
            ImageBlock block = image.ToImageBlock();
            PdfImageStyle style = block.Style ?? new PdfImageStyle();
            PageImage pageImage = CreatePageImage(block, style, imageX, imageBottomY);
            GetImageAnnotationBounds(pageImage, out double imageLeft, out _, out double imageRight, out _);
            IncludeHorizontalBounds(imageLeft, imageRight, ref visibleLeft, ref visibleRight);
            imageConsumedWidth += image.Width.ToPoints() + HeaderFooterInlineGap;
        }

        double shapeConsumedWidth = 0D;
        foreach (PdfHeaderFooterShape headerFooterShape in shapes) {
            if (headerFooterShape.Alignment != alignment) {
                continue;
            }

            double shapeX = groupX +
                (leadingWidth > 0D ? leadingWidth + HeaderFooterInlineGap : 0D) +
                shapeConsumedWidth;
            ShapeBlock shapeBlock = headerFooterShape.ToShapeBlock();
            double shapeBottomY = isHeader
                ? options.PageHeight.ToPoints() - options.MarginTop.ToPoints() + options.HeaderOffsetY.ToPoints() - shapeBlock.Shape.Height
                : options.MarginBottom.ToPoints() - options.FooterOffsetY.ToPoints();
            if (TryGetHeaderFooterShapeBounds(shapeBlock.Shape, shapeX, shapeBottomY, null, isHeader ? "Header" : "Footer", out double shapeLeft, out _, out double shapeWidth, out _)) {
                IncludeHorizontalBounds(shapeLeft, shapeLeft + shapeWidth, ref visibleLeft, ref visibleRight);
            }
            foreach (OfficeShape marker in CreateLineMarkerShapes(shapeBlock.Shape)) {
                if (TryGetShapePaintBounds(marker, shapeX, shapeBottomY + shapeBlock.Shape.Height - marker.Height,
                        null, isHeader ? "Header" : "Footer", "marker", out double markerLeft, out _, out double markerWidth, out _))
                    IncludeHorizontalBounds(markerLeft, markerLeft + markerWidth, ref visibleLeft, ref visibleRight);
            }
            shapeConsumedWidth += headerFooterShape.Width.ToPoints() + HeaderFooterInlineGap;
        }

        return !double.IsPositiveInfinity(visibleLeft) && !double.IsNegativeInfinity(visibleRight);
    }

    private static void IncludeHorizontalBounds(double left, double right, ref double visibleLeft, ref double visibleRight) {
        visibleLeft = System.Math.Min(visibleLeft, left);
        visibleRight = System.Math.Max(visibleRight, right);
    }

    internal static double MeasureWidestHeaderFooterText(PdfCreateOptions options, OfficeAlignment alignment, bool isHeader) {
        // The pages are not counted yet. 888 is the widest Roman number below 1,000.
        int number = options.PageNumberStyle == PdfPageNumberStyle.Arabic ? 88888 : 888;
        double width = 0D;
        // The first, an even and an odd page can each have their own text.
        for (int page = 1; page <= 3; page++)
            width = System.Math.Max(width, MeasureHeaderFooterTextWidth(options, page, number, number, number, alignment, isHeader));
        return width;
    }

    private static double MeasureHeaderFooterTextWidth(
        PdfCreateOptions opts,
        int variantPage,
        int page,
        int pages,
        int documentPages,
        OfficeAlignment alignment,
        bool isHeader) {
        // A rich story can retain a backup projection without painting that text.
        // Match the serializer's active-text decision before measuring zone bounds.
        if (!(isHeader ? opts.HasHeaderTextContentForPage(variantPage) : opts.HasFooterTextContentForPage(variantPage)))
            return 0D;
        PdfStandardFont font = isHeader ? opts.HeaderFont : opts.FooterFont;
        double fontSize = isHeader ? opts.HeaderFontSize.ToPoints() : opts.FooterFontSize.ToPoints();
        var zones = isHeader ? opts.GetHeaderZonesForPage(variantPage) : opts.GetFooterZonesForPage(variantPage);
        PdfPageTextZoneSegments? zoneSegments = isHeader ? opts.GetHeaderZoneSegmentsForPage(variantPage) : opts.GetFooterZoneSegmentsForPage(variantPage);
        System.Collections.Generic.List<PdfFooterSegment>? alignedZoneSegments = alignment switch {
            OfficeAlignment.Center => zoneSegments?.Center,
            OfficeAlignment.Right => zoneSegments?.Right,
            _ => zoneSegments?.Left
        };
        string? text = alignment switch {
            OfficeAlignment.Center => zones.Center,
            OfficeAlignment.Right => zones.Right,
            _ => zones.Left
        };
        System.Collections.Generic.IReadOnlyList<PdfTextRun>? runs = null;

        if (alignedZoneSegments != null && alignedZoneSegments.Count > 0) {
            runs = BuildPageTextRunsFromSegments(alignedZoneSegments, page, pages, documentPages, font, fontSize, color: null, opts, isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily);
        } else if (!string.IsNullOrEmpty(text)) {
            text = FormatPageText(text!, page, pages, documentPages, opts.PageNumberStyle);
        } else if ((isHeader ? opts.HasHeaderTextContentForPage(variantPage) : opts.HasFooterTextContentForPage(variantPage)) &&
                   !HasPageTextZones(zones) &&
                   alignment == (isHeader ? opts.HeaderAlign : opts.FooterAlign)) {
            var segments = isHeader ? opts.GetHeaderSegmentsForPage(variantPage) : opts.GetFooterSegmentsForPage(variantPage);
            if (segments != null && segments.Count > 0) {
                runs = BuildPageTextRunsFromSegments(
                    segments,
                    page,
                    pages,
                    documentPages,
                    font,
                    fontSize,
                    color: null,
                    opts,
                    isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily);
            } else {
                text = FormatPageText(
                    isHeader ? opts.GetHeaderFormatForPage(variantPage) : opts.GetFooterFormatForPage(variantPage),
                    page,
                    pages,
                    documentPages,
                    opts.PageNumberStyle);
            }
        }

        if (runs == null && !string.IsNullOrEmpty(text)) {
            runs = BuildPageTextRuns(text!, font, fontSize, color: null, opts, isHeader ? opts.HeaderFontFamily : opts.FooterFontFamily);
        }

        return runs == null ? 0D : MeasurePageTextRuns(WrapPageText(runs, opts, alignment, variantPage, font, fontSize, isHeader), font, fontSize, opts);
    }

    private readonly record struct PageTextZoneLayout(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs,
        double X,
        double Baseline,
        double TextWidth,
        OfficeAlignment Align);

    private readonly record struct HeaderFooterGroupLayout(double X, double Width);

}

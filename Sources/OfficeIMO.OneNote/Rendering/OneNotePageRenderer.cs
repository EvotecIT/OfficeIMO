using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>Projects typed OneNote pages into the shared dependency-free Drawing scene.</summary>
internal static partial class OneNotePageRenderer {
    /// <summary>Number of typographic points represented by one native OneNote half-inch unit.</summary>
    public const double PointsPerHalfInch = 36D;

    /// <summary>Creates a Drawing scene and structured rendering diagnostics for a page.</summary>
    public static OneNotePageVisualSnapshot CreateSnapshot(OneNotePage page, OneNotePageRenderingOptions? options = null) {
        ArgumentNullException.ThrowIfNull(page);
        OneNotePageRenderingOptions effective = options?.Clone() ?? new OneNotePageRenderingOptions();
        effective.Validate();
        effective.Math = effective.CreateMathOptions();
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        var imageCache = new Dictionary<OneNoteImage, ImageRenderData>();
        (double width, double height) = ResolveCanvasSize(page, effective, imageCache);
        var drawing = new OfficeDrawing(width, height).ApplyImageExportOptions(effective);
        OfficeShape background = OfficeShape.Rectangle(width, height);
        background.FillColor = effective.BackgroundColor;
        background.StrokeWidth = 0D;
        drawing.AddShape(background, 0D, 0D);

        var context = new RenderContext(drawing, effective, diagnostics, page.RightToLeft == true, imageCache);
        foreach (OneNoteElement element in page.DirectContent) {
            if (element is OneNoteImage image && image.IsBackground == true) {
                context.RenderElement(element, 0D, 0D, width, 0D, forcePageBounds: true);
            }
        }

        double marginLeft = ResolveMargin(page.Margins.OriginXHalfInches, page.Margins.LeftHalfInches, 1D) * PointsPerHalfInch;
        double marginTop = ResolveMargin(page.Margins.OriginYHalfInches, page.Margins.TopHalfInches, 0.5D) * PointsPerHalfInch;
        double marginRight = Math.Max(0D, (page.Margins.RightHalfInches ?? 1D) * PointsPerHalfInch);
        double bodyWidth = Math.Max(1D, width - marginLeft - marginRight);
        double flowY = marginTop;
        double pendingFlowSpace = 0D;
        if (effective.Includes(OneNotePageContent.Title) && !string.IsNullOrWhiteSpace(page.Title)) {
            double titleHeight = Math.Min(42D, Math.Max(22D, height - flowY));
            var titleFont = new OfficeFontInfo(effective.DefaultFont.FamilyName, 17D, OfficeFontStyle.Bold);
            string titleText = OneNoteTextNormalizer.Normalize(page.Title);
            drawing.AddText(
                titleText,
                Clamp(marginLeft, 0D, Math.Max(0D, width - 1D)),
                Clamp(flowY, 0D, Math.Max(0D, height - 1D)),
                Math.Max(1D, Math.Min(bodyWidth, width - marginLeft)),
                Math.Max(1D, Math.Min(titleHeight, height - flowY)),
                titleFont,
                OfficeColor.Black,
                page.RightToLeft == true ? OfficeTextAlignment.Right : OfficeTextAlignment.Left,
                wrapText: false);
            flowY += titleHeight + 12D;
        }

        foreach (OneNoteOutline outline in page.Outlines) {
            double x = outline.Layout?.XHalfInches.HasValue == true ? outline.Layout.XHalfInches.Value * PointsPerHalfInch : marginLeft;
            double y = outline.Layout?.YHalfInches.HasValue == true ? outline.Layout.YHalfInches.Value * PointsPerHalfInch : flowY + pendingFlowSpace;
            double outlineWidth = ResolveWidth(outline.Layout, bodyWidth, width - x);
            double used = context.RenderElement(outline, x, y, outlineWidth, 0D);
            if (outline.Layout?.YHalfInches.HasValue != true) {
                flowY = Math.Max(flowY, y + used);
                pendingFlowSpace = 6D;
            }
        }

        context.ResetListNumbering();
        foreach (OneNoteElement element in page.DirectContent) {
            if (element is OneNoteImage image && image.IsBackground == true) continue;
            double x = element.Layout?.XHalfInches.HasValue == true ? element.Layout.XHalfInches.Value * PointsPerHalfInch : marginLeft;
            double y = element.Layout?.YHalfInches.HasValue == true
                ? element.Layout.YHalfInches.Value * PointsPerHalfInch
                : flowY + Math.Max(pendingFlowSpace, RenderContext.ParagraphSpaceBefore(element));
            double available = ResolveWidth(element.Layout, bodyWidth, width - x);
            double used = context.RenderElement(element, x, y, available, 0D);
            if (element.Layout?.YHalfInches.HasValue != true) {
                flowY = Math.Max(flowY, y + used);
                pendingFlowSpace = element is OneNoteParagraph ? RenderContext.ParagraphSpaceAfter(element) : 6D;
            }
        }

        drawing.AppendFontDiagnostics(diagnostics, "OneNote page");
        return new OneNotePageVisualSnapshot(drawing, diagnostics.AsReadOnly());
    }

    /// <summary>Creates a Drawing scene for a page.</summary>
    public static OfficeDrawing Render(OneNotePage page, OneNotePageRenderingOptions? options = null) =>
        CreateSnapshot(page, options).Drawing;

    private static (double Width, double Height) ResolveCanvasSize(
        OneNotePage page,
        OneNotePageRenderingOptions options,
        IDictionary<OneNoteImage, ImageRenderData> imageCache) {
        (double namedWidth, double namedHeight) = page.PageSize.HasValue &&
            page.PageSize != OneNotePageSize.Automatic && page.PageSize != OneNotePageSize.Custom
            ? OneNotePageGeometry.GetNamedSizePoints(page.PageSize.Value, page.Orientation)
            : OneNotePageGeometry.GetNamedSizePoints(OneNotePageSize.Letter, page.Orientation);
        double width = page.WidthHalfInches.HasValue ? page.WidthHalfInches.Value * PointsPerHalfInch : namedWidth;
        double height = page.HeightHalfInches.HasValue ? page.HeightHalfInches.Value * PointsPerHalfInch : namedHeight;
        bool automatic = page.PageSize == null || page.PageSize == OneNotePageSize.Automatic;
        if (automatic) {
            width = Math.Max(width, options.AutomaticPageWidth.ToPoints());
            (double preliminaryRight, _) = EstimateContentBounds(page, options, width, imageCache);
            width = Math.Max(width, preliminaryRight + options.AutomaticPagePadding.ToPoints());
            (double contentRight, double contentBottom) = EstimateContentBounds(page, options, width, imageCache);
            width = Math.Max(width, Math.Max(options.AutomaticPageWidth.ToPoints(), contentRight + options.AutomaticPagePadding.ToPoints()));
            height = Math.Max(height, Math.Max(options.AutomaticPageHeight.ToPoints(), contentBottom + options.AutomaticPagePadding.ToPoints()));
        }
        return (Math.Max(1D, width), Math.Max(1D, height));
    }

    private static (double Right, double Bottom) EstimateContentBounds(
        OneNotePage page,
        OneNotePageRenderingOptions options,
        double canvasWidth,
        IDictionary<OneNoteImage, ImageRenderData> imageCache) {
        var estimator = new RenderContext(
            new OfficeDrawing(Math.Max(1D, canvasWidth), 1D).ApplyImageExportOptions(options),
            options,
            new List<OfficeImageExportDiagnostic>(),
            page.RightToLeft == true,
            imageCache);
        double marginLeft = ResolveMargin(page.Margins.OriginXHalfInches, page.Margins.LeftHalfInches, 1D) * PointsPerHalfInch;
        double marginTop = ResolveMargin(page.Margins.OriginYHalfInches, page.Margins.TopHalfInches, 0.5D) * PointsPerHalfInch;
        double marginRight = Math.Max(0D, (page.Margins.RightHalfInches ?? 1D) * PointsPerHalfInch);
        double bodyWidth = Math.Max(1D, canvasWidth - marginLeft - marginRight);
        double right = 0D;
        double bottom = 0D;
        double flow = marginTop;
        double pendingSpace = 0D;
        if (options.Includes(OneNotePageContent.Title) && !string.IsNullOrWhiteSpace(page.Title)) flow += 54D;
        foreach (OneNoteOutline outline in page.Outlines) {
            double x = outline.Layout?.XHalfInches.HasValue == true ? outline.Layout.XHalfInches.Value * PointsPerHalfInch : marginLeft;
            double y = outline.Layout?.YHalfInches.HasValue == true ? outline.Layout.YHalfInches.Value * PointsPerHalfInch : flow + pendingSpace;
            double width = ResolveEstimatedWidth(outline, bodyWidth, options);
            estimator.ResetListNumbering();
            (double childRight, double childBottom) = estimator.MeasureElementsBounds(outline.Children, width);
            double height = outline.Layout?.HeightHalfInches.HasValue == true
                ? outline.Layout.HeightHalfInches.Value * PointsPerHalfInch
                : childBottom;
            right = Math.Max(right, x + Math.Max(width, childRight));
            bottom = Math.Max(bottom, y + height);
            if (outline.Layout?.YHalfInches.HasValue != true) {
                flow = Math.Max(flow, y + height);
                pendingSpace = 6D;
            }
        }
        estimator.ResetListNumbering();
        estimator.MeasureWithTemporaryListNumbering(() => {
            foreach (OneNoteElement element in page.DirectContent) {
                if (element is OneNoteImage background && background.IsBackground == true) continue;
                double x = element.Layout?.XHalfInches.HasValue == true ? element.Layout.XHalfInches.Value * PointsPerHalfInch : marginLeft;
                double y = element.Layout?.YHalfInches.HasValue == true
                    ? element.Layout.YHalfInches.Value * PointsPerHalfInch
                    : flow + Math.Max(pendingSpace, RenderContext.ParagraphSpaceBefore(element));
                double elementWidth = ResolveEstimatedWidth(element, bodyWidth, options);
                double elementHeight = estimator.MeasureElementHeight(element, elementWidth);
                right = Math.Max(right, x + estimator.MeasureElementWidthExtent(element, elementWidth));
                bottom = Math.Max(bottom, y + elementHeight);
                if (element.Layout?.YHalfInches.HasValue != true) {
                    flow = Math.Max(flow, y + elementHeight);
                    pendingSpace = element is OneNoteParagraph ? RenderContext.ParagraphSpaceAfter(element) : 6D;
                }
            }
        });
        return (right, Math.Max(bottom, flow + pendingSpace));
    }

    private static double ResolveEstimatedWidth(
        OneNoteElement element,
        double fallback,
        OneNotePageRenderingOptions options) {
        if (element is OneNoteImage image) {
            double? requested = image.Layout?.WidthHalfInches ?? image.WidthHalfInches;
            return ResolveBoundedImageDimension(requested, fallback, options.MaxImageDimension.ToPoints());
        }
        if (element.Layout?.WidthHalfInches.HasValue == true) return Math.Max(1D, element.Layout.WidthHalfInches.Value * PointsPerHalfInch);
        if (element is OneNoteInk ink) {
            OfficeInkBounds bounds = ink.Ink.GetBounds();
            if (!bounds.IsEmpty) return Math.Max(1D, (bounds.X + bounds.Width) * PointsPerHalfInch);
        }
        if (element is OneNoteMath math) {
            return Math.Max(1D, OfficeMathRenderer.Measure(math.GetExpression(), options.Math).Width);
        }
        return Math.Max(1D, fallback);
    }

    private static double ResolveBoundedImageDimension(double? halfInches, double fallback, double maximumPoints) {
        if (!halfInches.HasValue || double.IsNaN(halfInches.Value) || halfInches.Value <= 0D) {
            return Math.Max(1D, Math.Min(fallback, maximumPoints));
        }
        if (double.IsInfinity(halfInches.Value) || halfInches.Value >= maximumPoints / PointsPerHalfInch) {
            return maximumPoints;
        }
        return Math.Max(1D, Math.Min(halfInches.Value * PointsPerHalfInch, maximumPoints));
    }

    private static double ResolveMargin(double? origin, double? margin, double fallback) => origin ?? margin ?? fallback;

    private static double ResolveWidth(OneNoteLayout? layout, double fallback, double remaining) {
        double value = layout?.WidthHalfInches.HasValue == true ? layout.WidthHalfInches.Value * PointsPerHalfInch : fallback;
        return Math.Max(1D, Math.Min(value, Math.Max(1D, remaining)));
    }

    private static double Clamp(double value, double minimum, double maximum) => Math.Max(minimum, Math.Min(maximum, value));
}

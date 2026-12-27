using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgPage {
    private static bool PrepareTextBoxLayout(OdgShape shape) => IsOrdinaryTextBox(shape) &&
        (HasInstanceTextBoxSize(shape) || shape.ReadGraphicProperty(OdfNamespaces.Draw + "auto-grow-height") != "false" ||
            shape.ReadGraphicProperty(OdfNamespaces.Draw + "auto-grow-width") == "true");

    private static bool ReadProjectionGrowth(OdgShape shape, string name, HashSet<string> losses) {
        string? value = shape.ReadGraphicProperty(OdfNamespaces.Draw + name);
        if (value is not (null or "false" or "true")) losses.Add("text-auto-size");
        // A text box grows downwards unless it says otherwise.
        return value == null ? name == "auto-grow-height" && IsOrdinaryTextBox(shape) && !IsFitted(shape) : value == "true";
    }

    private static bool IsFitted(OdgShape shape) {
        try { return shape.TextFitMode is not (null or OdfTextFitMode.None); }
        catch (NotSupportedException) { return true; }
    }

    private static double VerticalShare(OfficeTextVerticalAlignment vertical) => vertical switch {
        OfficeTextVerticalAlignment.Center => 0.5D, OfficeTextVerticalAlignment.Bottom => 1D, _ => 0D
    };

    /// <summary>How far text or a frame that grew by <paramref name="room"/> below zero moves back, for the share of the growth on the near side.</summary>
    private static double AlignTextOverflow(double room, double share) => room < 0D ? room * share : 0D;

    private static double AlignmentShare(OfficeAlignment? alignment) => alignment switch {
        OfficeAlignment.Center => 0.5D, OfficeAlignment.Right or OfficeAlignment.End => 1D, _ => 0D
    };

    /// <summary>The alignment that a shape gives its text, whatever its paragraphs say.</summary>
    private static OfficeAlignment? ReadTextStyleAlignment(OdgShape shape) =>
        OdfTextStyleResolver.ResolveShape(shape.Document.Styles, shape.Element, shape.Element, shape.PartPath)
            .Concat(shape.Document.Styles.FindDefault(OdfStyleFamily.Graphic) is { } inherited ? new[] { inherited } : Array.Empty<OdfStyle>())
            .Select(static style => OdfAlignment.ParseAlignment((string?)style.ParagraphProperties?.Attribute(OdfNamespaces.Fo + "text-align")))
            .FirstOrDefault(static alignment => alignment != null);

    /// <summary>The size text needs when its frame does not grow with it, and how much of the added width is text and not room for its ink. Viewers let such text run over the edges of the shape.</summary>
    private static (double Width, double Height, OfficeTextPadding Padding, double TextOverflow) MeasureTextOverflow(OfficeDrawing target, IReadOnlyList<OfficeRichTextParagraph> paragraphs,
        double width, double height, OfficeTextPadding padding, bool wrapText, CancellationToken cancellationToken, OfficeDrawingTextMetrics? layoutMetrics) {
        if (width <= 0D || height < 0D) return (width, height, padding, 0D);
        // Padding never takes the whole width of a small shape.
        if (width - padding.Horizontal <= 0D) padding = new OfficeTextPadding(0D, padding.Top, 0D, padding.Bottom);
        OfficeDrawingTextMetrics metrics = ResolveTextMetrics(target, layoutMetrics, cancellationToken);
        double contentWidth = width - padding.Horizontal, textOverflow = 0D;
        if (!wrapText) {
            textOverflow = Math.Max(0D, OfficeDrawingTextLayout.NaturalParagraphWidth(paragraphs, metrics, cancellationToken) - contentWidth);
            contentWidth = Math.Max(contentWidth, OfficeDrawingTextLayout.RequiredParagraphFrameWidth(paragraphs, metrics, cancellationToken));
        }
        OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.CreateParagraphsWithMetrics(paragraphs, contentWidth, double.MaxValue, metrics, wrapText, cancellationToken: cancellationToken);
        double needed = OfficeDrawingTextLayout.RequiredFrameHeight(layout, metrics.MeasurePaintBounds, metrics.MeasureSegmentPaintBounds) + padding.Vertical;
        return (Math.Max(width, contentWidth + padding.Horizontal), needed > height + 0.01D ? needed : height, padding, textOverflow);
    }

    private static bool HasInstanceTextBoxSize(OdgShape shape) => shape.TextRoot.Name == OdfNamespaces.Draw + "text-box" &&
        new[] { "min-height", "min-width", "max-height", "max-width" }.Any(name =>
            shape.TextRoot.Attribute(OdfNamespaces.Fo + name) != null);

    private static OfficeDrawing GrowTextBox(OdgShape shape, OfficeDrawing target, IReadOnlyList<OfficeRichTextParagraph> paragraphs,
        ref double width, ref double height, OfficeTextPadding padding, OfficeTextAreaAlignment areaAlignment,
        OfficeTextVerticalAlignment vertical, bool wrapText, bool growHeight, bool growWidth,
        HashSet<string> losses, OdfConversionReport report, string feature,
        CancellationToken cancellationToken, OfficeDrawingTextMetrics? layoutMetrics, TextBoxConstraints? constraints,
        out bool normalizeHorizontalPaint) {
        normalizeHorizontalPaint = false;
        if (!growHeight && !growWidth) return target;
        bool fitting;
        try { fitting = shape.TextFitMode is not (null or OdfTextFitMode.None); }
        catch (NotSupportedException) { fitting = true; }
        if (!IsOrdinaryTextBox(shape) ||
            fitting || losses.Contains("writing-mode") || losses.Contains("wrap-option") || losses.Contains("text-area-alignment") ||
            losses.Contains("text-auto-size") || losses.Contains("text-size-constraints") ||
            losses.Contains("text-chain-flow") ||
            shape.Element.Attribute(OdfNamespaces.Style + "rel-width") != null ||
            shape.Element.Attribute(OdfNamespaces.Style + "rel-height") != null ||
            (string?)shape.Element.Attribute(OdfNamespaces.Text + "anchor-type") is not (null or "page")) {
            losses.Add("text-auto-size");
            return target;
        }
        cancellationToken.ThrowIfCancellationRequested();
        OfficeDrawingTextMetrics metrics = ResolveTextMetrics(target, layoutMetrics, cancellationToken);
        // ODF 1.4 section 20.98: horizontal major flow grows first. A maximum
        // width can leave wrapping; only then measure growth in the other axis.
        if (growWidth) {
            double requiredWidth = OfficeDrawingTextLayout.RequiredParagraphFrameWidth(paragraphs, metrics, cancellationToken);
            width = Math.Max(width, requiredWidth + padding.Horizontal);
            if (constraints?.MaximumWidth is double maximumWidth) width = Math.Min(width, maximumWidth);
        }
        double contentWidth = width - padding.Horizontal;
        if (growHeight && contentWidth > 0D) {
            OfficeRichTextBlockLayout measured;
            if (growWidth) {
                var measuringText = new OfficeDrawingRichText(Array.Empty<OfficeRichTextRun>(), 0, 0,
                    contentWidth, double.MaxValue, wrapText: wrapText).WithParagraphs(paragraphs).WithTextAreaAlignment(areaAlignment);
                measuringText.NormalizeHorizontalPaint = true;
                measured = OfficeDrawingTextLayout.CreateWithMetrics(measuringText, contentWidth, double.MaxValue, metrics);
            }
            else measured = OfficeDrawingTextLayout.CreateParagraphsWithMetrics(paragraphs, contentWidth,
                double.MaxValue, metrics, wrapText, cancellationToken: cancellationToken);
            double requiredHeight = OfficeDrawingTextLayout.RequiredFrameHeight(measured, metrics.MeasurePaintBounds, metrics.MeasureSegmentPaintBounds);
            height = Math.Max(height, requiredHeight + padding.Vertical);
            if (constraints?.MaximumHeight is double maximumHeight) height = Math.Min(height, maximumHeight);
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (double.IsNaN(width) || double.IsInfinity(width) || double.IsNaN(height) || double.IsInfinity(height))
            throw new NotSupportedException("Text-box growth exceeds the finite drawing canvas.");
        target = ResizeTextCanvas(target, width, height);
        normalizeHorizontalPaint = growWidth;
        report.Add(feature + ":text-auto-size", OdfConversionMappingStatus.Approximated,
            message: "A horizontal text box grows using shared paragraph, font and paint measurement. Width grows before height; wrapping is measured at the resolved width. " +
                "Instance minima replace saved dimensions; matching maxima cap the corresponding enabled growth. Without an instance minimum the saved dimension remains the floor. " +
                "Native metrics and later font-provider changes can alter growth. ODF geometry is unchanged.");
        return target;
    }
}

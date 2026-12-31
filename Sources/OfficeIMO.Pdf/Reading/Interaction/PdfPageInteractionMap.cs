using System.Globalization;
using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>
/// Dependency-free text-selection and hit-test projection for one rendered PDF page.
/// Coordinates use the visual page's top-left origin after CropBox and page rotation are applied.
/// </summary>
/// <remarks>Visual coordinates are numeric physical points (1/72 inch), with a top-left origin after crop, rotation and /UserUnit scaling. Use the page coordinate mapping methods when calling native read/edit APIs.</remarks>
public sealed partial class PdfPageInteractionMap {
    private PdfPageInteractionMap(
        int pageNumber,
        double width,
        double height,
        IReadOnlyList<PdfPageInteractionRegion> regions) {
        PageNumber = pageNumber;
        Width = width;
        Height = height;
        Regions = regions;
        TextRegions = regions.Where(static region => region.Kind == PdfInteractionKind.Text).ToArray();
    }

    /// <summary>One-based page number.</summary>
    public int PageNumber { get; }

    /// <summary>Visual page width in PDF points after page rotation.</summary>
    public double Width { get; }

    /// <summary>Visual page height in PDF points after page rotation.</summary>
    public double Height { get; }

    /// <summary>All text, image, link, annotation, and form-widget regions.</summary>
    public IReadOnlyList<PdfPageInteractionRegion> Regions { get; }

    /// <summary>Text-element regions in content extraction order.</summary>
    public IReadOnlyList<PdfPageInteractionRegion> TextRegions { get; }

    /// <summary>Builds an interaction map from PDF bytes.</summary>
    internal static PdfPageInteractionMap Create(
        byte[] pdf,
        int pageNumber,
        PdfPageInteractionOptions? options = null,
        PdfLoadOptions? readOptions = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        return Create(PdfReadDocument.Open(pdf, readOptions, cancellationToken), pdf, pageNumber, options, cancellationToken);
    }

    /// <summary>Builds an interaction map from a document that is already open; <paramref name="pdf"/> holds its bytes.</summary>
    internal static PdfPageInteractionMap Create(
        PdfReadDocument document,
        byte[] pdf,
        int pageNumber,
        PdfPageInteractionOptions? options,
        CancellationToken cancellationToken) {
        if (pageNumber <= 0) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber), "Page number must be positive.");
        }

        PdfPageInteractionOptions effective = options ?? new PdfPageInteractionOptions();
        if (effective.MaxTextRegions <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Maximum text regions must be positive.");
        }
        if (effective.MaxImageRegions <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Maximum image regions must be positive.");
        }

        if (pageNumber > document.Pages.Count) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber), "Page number exceeds the PDF page count.");
        }

        PdfReadPage page = document.Pages[pageNumber - 1];
        (double Width, double Height) size = page.GetInteractionPageSize();
        var regions = new List<PdfPageInteractionRegion>();
        var watermarkIdentity = page.CreateWatermarkIdentityResolver();
        AddTextRegions(page, size.Width, size.Height, effective, regions, watermarkIdentity, cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (effective.TextOnly) return new PdfPageInteractionMap(pageNumber, size.Width, size.Height, regions.AsReadOnly());
        PdfPageInfo pageInfo = PdfInspector.ReadPageInfo(document, pageNumber, cancellationToken);
        AddImageRegions(document, pdf, page, pageNumber, size.Width, size.Height, effective, regions, watermarkIdentity);
        AddLinkRegions(page, pageInfo, size.Height, regions);
        AddAnnotationRegions(page, pageInfo, size.Height, regions);
        AddFormWidgetRegions(page, pageInfo, size.Height, regions);
        return new PdfPageInteractionMap(pageNumber, size.Width, size.Height, regions.AsReadOnly());
    }

    private static void AddImageRegions(
        PdfReadDocument document,
        byte[] pdf,
        PdfReadPage page,
        int pageNumber,
        double pageWidth,
        double pageHeight,
        PdfPageInteractionOptions options,
        List<PdfPageInteractionRegion> regions,
        Func<PdfContentOrderKey?, string?> watermarkIdentity) {
        // Keep a small allowance for hidden or off-page placements while bounding
        // discovery before the editor creates normalized placement copies.
        int discoveryLimit = options.MaxImageRegions > (int.MaxValue - 32) / 4
            ? int.MaxValue
            : Math.Max(32, options.MaxImageRegions * 4);
        IReadOnlyList<PdfImagePlacement> placements = PdfImageEditor.Placements(
            document, pdf, pageNumber, discoveryLimit, nameof(options.MaxImageRegions));
        (double originX, double originY) = page.GetPageBoundaryOrigin();
        int emitted = 0;
        for (int i = 0; i < placements.Count; i++) {
            PdfImagePlacement placement = placements[i];
            if (!TryGetVisibleImageGeometry(
                    page,
                    placement,
                    originX,
                    originY,
                    pageWidth,
                    pageHeight,
                    out PdfSelectionQuad? quad,
                    out _)) continue;
            if (emitted >= options.MaxImageRegions) {
                throw PdfReadLimit.Exceeded(nameof(options.MaxImageRegions), options.MaxImageRegions, emitted + 1L);
            }
            regions.Add(new PdfPageInteractionRegion(
                PdfInteractionKind.Image,
                quad!,
                subtype: "Image",
                objectNumber: placement.ObjectNumber == 0 ? null : placement.ObjectNumber,
                imagePlacement: placement,
                watermarkId: watermarkIdentity(placement.ContentOrderKey)));
            emitted++;
        }
    }

    internal static bool TryGetVisibleImageBounds(
        PdfReadPage page,
        PdfImagePlacement placement,
        out PdfVisualBounds bounds) {
        (double pageWidth, double pageHeight) = page.GetInteractionPageSize();
        (double originX, double originY) = page.GetPageBoundaryOrigin();
        return TryGetVisibleImageGeometry(
            page,
            placement,
            originX,
            originY,
            pageWidth,
            pageHeight,
            out _,
            out bounds);
    }

    private static bool TryGetVisibleImageGeometry(
        PdfReadPage page,
        PdfImagePlacement placement,
        double originX,
        double originY,
        double pageWidth,
        double pageHeight,
        out PdfSelectionQuad? quad,
        out PdfVisualBounds bounds) {
        quad = null;
        bounds = default;
        double opacity = placement.EffectiveOpacity;
        if (opacity <= 0D || double.IsNaN(opacity) || double.IsInfinity(opacity)) return false;
        PdfSelectionQuad candidate = FromImagePlacement(page, placement, originX, originY, pageHeight);
        if (!TryApplyImageClip(page, placement, pageHeight, ref candidate) ||
            !candidate.Intersects(0D, 0D, pageWidth, pageHeight)) return false;
        double left = Math.Max(0D, candidate.Left);
        double top = Math.Max(0D, candidate.Top);
        double right = Math.Min(pageWidth, candidate.Right);
        double bottom = Math.Min(pageHeight, candidate.Bottom);
        if (right <= left || bottom <= top) return false;
        quad = candidate;
        bounds = new PdfVisualBounds(left, top, right, bottom);
        return true;
    }

    internal static IReadOnlyList<PdfSelectionQuad> GetOcrOverlapTextSpanBounds(PdfReadPage page,
        int maximumSpans, string spanLimitName, int maximumCharacters, string characterLimitName, System.Threading.CancellationToken cancellationToken) {
        // Text that cannot be decoded is left out: it says nothing that recognition would repeat.
        IReadOnlyList<PdfTextSpan> spans = page.GetInteractionTextSpans(maximumSpans, maximumCharacters, cancellationToken,
            static (_, _) => { }, spanLimitName, characterLimitName);
        if (spans.Count > maximumSpans)
            throw PdfReadLimit.Exceeded(spanLimitName, maximumSpans, spans.Count);
        (double pageWidth, double pageHeight) = page.GetInteractionPageSize();
        var bounds = new List<PdfSelectionQuad>(spans.Count);
        var geometryBudget = new PdfReadPage.VisualGeometryBudget();
        long inspectedCharacters = 0;
        for (int spanIndex = 0; spanIndex < spans.Count; spanIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfTextSpan span = spans[spanIndex];
            inspectedCharacters += span.Text.Length;
            if (inspectedCharacters > maximumCharacters)
                throw PdfReadLimit.Exceeded(characterLimitName, maximumCharacters, inspectedCharacters);
            // Rendering mode 3 is the standard invisible searchable-text layer. Include it
            // for OCR deduplication without allowing other concealed/clipped text to mask pixels.
            if (!HasReadableText(span) || (!span.IsVisible && span.TextRenderingMode != 3)) continue;

            TextElementEnumerator enumerator = StringInfo.GetTextElementEnumerator(span.Text);
            int elementCount = 0;
            while (enumerator.MoveNext()) elementCount++;
            if (elementCount == 0) continue;

            double totalAdvance = Math.Abs(span.Advance);
            if (totalAdvance <= 0D) {
                totalAdvance = elementCount * Math.Max(1D, span.FontSize * 0.5D);
            }
            double radians = span.RotationDegrees * Math.PI / 180D;
            double directionX = Math.Cos(radians);
            double directionY = Math.Sin(radians);
            double normalX = -directionY;
            double normalY = directionX;
            PdfSelectionQuad quad = FromVisualBaseline(
                span.X,
                span.Y,
                span.X + directionX * totalAdvance,
                span.Y + directionY * totalAdvance,
                normalX,
                normalY,
                Math.Max(1D, span.FontSize),
                Math.Max(0.5D, span.FontSize * 0.2D),
                pageHeight);
            if (span.ClipPath.HasValue) {
                PdfPageClipPath clip = span.ClipPath.Value;
                if (clip.Width <= 0D || clip.Height <= 0D ||
                    clip.CanProveNoPositiveAreaIntersection(
                        PdfPageClipPath.Rectangle(quad.Left, quad.Top, quad.Width, quad.Height),
                        geometryBudget)) {
                    continue;
                }
            }
            if (quad.Intersects(0D, 0D, pageWidth, pageHeight)) bounds.Add(quad);
        }
        return bounds.Count == 0 ? Array.Empty<PdfSelectionQuad>() : bounds.AsReadOnly();
    }

    /// <summary>
    /// Returns whether most characters of a run are known. Codes without a mapping are still given some text, but reading
    /// leaves that out, so recognition is then the only source of the words.
    /// </summary>
    internal static bool HasReadableText(PdfTextSpan span) {
        string? text = span.DecodingEvidence.FailureCode is null ? span.Text : span.PartlyMappedText?.Text;
        if (text is null) return false;
        int readable = 0, unreadable = 0;
        foreach (char character in text) {
            if (character == '\uFFFD' || char.IsControl(character)) unreadable++;
            else if (!char.IsWhiteSpace(character)) readable++;
        }
        return readable > unreadable;
    }

    /// <summary>Returns all regions containing a visual top-left page coordinate.</summary>
    public IReadOnlyList<PdfPageInteractionRegion> HitTest(double x, double y, double tolerance = 0D) {
        if (!IsFinite(x) || !IsFinite(y)) {
            throw new ArgumentOutOfRangeException(nameof(x), "Hit-test coordinates must be finite.");
        }

        var matches = new List<PdfPageInteractionRegion>();
        for (int i = Regions.Count - 1; i >= 0; i--) {
            if (Regions[i].Quad.Contains(x, y, tolerance)) {
                matches.Add(Regions[i]);
            }
        }

        return matches.Count == 0 ? Array.Empty<PdfPageInteractionRegion>() : matches.AsReadOnly();
    }

    /// <summary>Returns text elements whose quads intersect a visual top-left selection rectangle.</summary>
    public IReadOnlyList<PdfPageInteractionRegion> SelectText(double x1, double y1, double x2, double y2) {
        if (!IsFinite(x1) || !IsFinite(y1) || !IsFinite(x2) || !IsFinite(y2)) {
            throw new ArgumentOutOfRangeException(nameof(x1), "Selection coordinates must be finite.");
        }

        double left = Math.Min(x1, x2);
        double top = Math.Min(y1, y2);
        double right = Math.Max(x1, x2);
        double bottom = Math.Max(y1, y2);
        var matches = new List<PdfPageInteractionRegion>();
        for (int i = 0; i < TextRegions.Count; i++) {
            if (TextRegions[i].Quad.Intersects(left, top, right, bottom)) {
                matches.Add(TextRegions[i]);
            }
        }

        return matches.Count == 0 ? Array.Empty<PdfPageInteractionRegion>() : matches.AsReadOnly();
    }

    /// <summary>Joins selected text elements in extraction order, with a space across a gap between words and a line
    /// break between lines where the text does not already contain one.</summary>
    public string GetSelectedText(double x1, double y1, double x2, double y2) =>
        JoinSelectedText(SelectText(x1, y1, x2, y2));

    /// <summary>All text of the page, joined like <see cref="GetSelectedText"/>.</summary>
    internal string GetText() => JoinSelectedText(TextRegions);

    private static string JoinSelectedText(IReadOnlyList<PdfPageInteractionRegion> selected) {
        var text = new StringBuilder();
        for (int i = 0; i < selected.Count; i++) {
            string element = selected[i].Text ?? string.Empty;
            if (i > 0 && text.Length > 0) {
                PdfTextBreak separator = GetTextBreak(selected[i - 1], selected[i]);
                if (separator == PdfTextBreak.Space && !char.IsWhiteSpace(text[text.Length - 1]) &&
                    (element.Length == 0 || !char.IsWhiteSpace(element[0]))) text.Append(' ');
                else if (separator == PdfTextBreak.Line && text[text.Length - 1] is not ('\r' or '\n') &&
                    (element.Length == 0 || element[0] is not ('\r' or '\n'))) text.Append(Environment.NewLine);
            }
            text.Append(element);
        }

        return text.ToString();
    }

    private static void AddTextRegions(
        PdfReadPage page,
        double pageWidth,
        double pageHeight,
        PdfPageInteractionOptions options,
        List<PdfPageInteractionRegion> regions,
        Func<PdfContentOrderKey?, string?> watermarkIdentity,
        IReadOnlyList<PdfTextSpan>? sourceSpans = null,
        Func<PdfSelectionQuad, bool>? include = null,
        CancellationToken cancellationToken = default) {
        IReadOnlyList<PdfTextSpan> spans = sourceSpans ?? page.GetInteractionTextSpans(int.MaxValue, int.MaxValue, cancellationToken,
            options.ReadableTextOnly ? static (_, _) => { } : null);
        int textIndex = 0;
        for (int spanIndex = 0; spanIndex < spans.Count; spanIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfTextSpan span = spans[spanIndex];
            bool ocrText = span.TextRenderingMode == 3 && !span.IsType3Font && options.IncludeTextRenderingMode3;
            if (string.IsNullOrEmpty(span.Text) || (!span.IsVisible && !options.IncludeInvisibleText && !ocrText)) {
                continue;
            }

            int[] elementStarts = StringInfo.ParseCombiningCharacters(span.Text);
            int elementCount = elementStarts.Length;
            if (elementCount == 0) {
                continue;
            }

            double[] elementBoundaries = GetTextElementAdvanceBoundaries(span, elementStarts);
            double radians = span.RotationDegrees * Math.PI / 180D;
            double directionX = Math.Cos(radians);
            double directionY = Math.Sin(radians);
            double normalX = -directionY;
            double normalY = directionX;
            double ascent = Math.Max(1D, span.FontSize);
            double descent = Math.Max(0.5D, span.FontSize * 0.2D);
            for (int elementIndex = 0; elementIndex < elementCount; elementIndex++) {
                int startIndex = elementStarts[elementIndex];
                int endIndex = elementIndex + 1 < elementCount ? elementStarts[elementIndex + 1] : span.Text.Length;
                string element = span.Text.Substring(startIndex, endIndex - startIndex);
                double startAdvance = elementBoundaries[elementIndex];
                double endAdvance = elementBoundaries[elementIndex + 1];
                double startX = span.X + directionX * startAdvance;
                double startY = span.Y + directionY * startAdvance;
                double endX = span.X + directionX * endAdvance;
                double endY = span.Y + directionY * endAdvance;
                PdfSelectionQuad quad = FromVisualBaseline(
                    startX, startY, endX, endY,
                    normalX, normalY, ascent, descent, pageHeight);
                if (!quad.Intersects(0D, 0D, pageWidth, pageHeight) || include?.Invoke(quad) == false) {
                    continue;
                }
                if (textIndex >= options.MaxTextRegions) {
                    if (options.ReadableTextOnly) return;
                    throw PdfReadLimit.Exceeded(nameof(options.MaxTextRegions), options.MaxTextRegions, textIndex + 1L);
                }
                regions.Add(new PdfPageInteractionRegion(
                    PdfInteractionKind.Text,
                    quad,
                    text: element,
                    textIndex: textIndex,
                    watermarkId: watermarkIdentity(span.ContentOrderKey)));
                textIndex++;
            }
        }
    }

    private static double[] GetTextElementAdvanceBoundaries(PdfTextSpan span, int[] elementStarts) {
        if (PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] characterBoundaries)) {
            var elementBoundaries = new double[elementStarts.Length + 1];
            for (int elementIndex = 0; elementIndex < elementStarts.Length; elementIndex++) {
                elementBoundaries[elementIndex] = characterBoundaries[elementStarts[elementIndex]];
            }
            elementBoundaries[elementBoundaries.Length - 1] = characterBoundaries[characterBoundaries.Length - 1];
            return elementBoundaries;
        }

        double totalAdvance = Math.Abs(span.Advance);
        if (!IsFinite(totalAdvance) || totalAdvance <= 0D) {
            totalAdvance = elementStarts.Length * Math.Max(1D, span.FontSize * 0.5D);
        }

        var fallbackBoundaries = new double[elementStarts.Length + 1];
        double elementAdvance = totalAdvance / elementStarts.Length;
        for (int elementIndex = 1; elementIndex < fallbackBoundaries.Length; elementIndex++) {
            fallbackBoundaries[elementIndex] = elementIndex * elementAdvance;
        }
        return fallbackBoundaries;
    }

    private static void AddLinkRegions(PdfReadPage page, PdfPageInfo info, double pageHeight, List<PdfPageInteractionRegion> regions) {
        for (int i = 0; i < info.LinkAnnotations.Count; i++) {
            PdfLinkAnnotation link = info.LinkAnnotations[i];
            if (!TryFromUserRectangle(page, link.X1, link.Y1, link.X2, link.Y2, pageHeight, out PdfSelectionQuad? quad)) {
                continue;
            }
            regions.Add(new PdfPageInteractionRegion(
                PdfInteractionKind.Link,
                quad!,
                target: GetLinkTarget(link),
                subtype: "Link"));
        }
    }

    private static void AddAnnotationRegions(PdfReadPage page, PdfPageInfo info, double pageHeight, List<PdfPageInteractionRegion> regions) {
        for (int i = 0; i < info.Annotations.Count; i++) {
            PdfAnnotation annotation = info.Annotations[i];
            if (annotation.Subtype == "Link" || annotation.Subtype == "Widget") {
                continue;
            }

            if (!TryFromUserRectangle(page, annotation.X1, annotation.Y1, annotation.X2, annotation.Y2, pageHeight, out PdfSelectionQuad? quad)) {
                continue;
            }

            regions.Add(new PdfPageInteractionRegion(
                PdfInteractionKind.Annotation,
                quad!,
                text: annotation.Contents,
                subtype: annotation.Subtype,
                objectNumber: annotation.ObjectNumber));
        }
    }

    private static void AddFormWidgetRegions(PdfReadPage page, PdfPageInfo info, double pageHeight, List<PdfPageInteractionRegion> regions) {
        for (int i = 0; i < info.FormWidgets.Count; i++) {
            PdfFormWidget widget = info.FormWidgets[i];
            if (!TryFromUserRectangle(page, widget.X1, widget.Y1, widget.X2, widget.Y2, pageHeight, out PdfSelectionQuad? quad)) {
                continue;
            }
            regions.Add(new PdfPageInteractionRegion(
                PdfInteractionKind.FormWidget,
                quad!,
                fieldName: widget.FieldName,
                objectNumber: widget.ObjectNumber,
                subtype: "Widget"));
        }
    }

    private static bool TryFromUserRectangle(
        PdfReadPage page,
        double x1,
        double y1,
        double x2,
        double y2,
        double pageHeight,
        out PdfSelectionQuad? clipped) {
        (double X, double Y) topLeft = page.TransformPointToVisual(x1, y2);
        (double X, double Y) topRight = page.TransformPointToVisual(x2, y2);
        (double X, double Y) bottomRight = page.TransformPointToVisual(x2, y1);
        (double X, double Y) bottomLeft = page.TransformPointToVisual(x1, y1);
        var quad = new PdfSelectionQuad(
            ToTopLeft(topLeft, pageHeight),
            ToTopLeft(topRight, pageHeight),
            ToTopLeft(bottomRight, pageHeight),
            ToTopLeft(bottomLeft, pageHeight));
        (double Width, double Height) pageSize = page.GetInteractionPageSize();
        double left = Math.Max(0D, quad.Left);
        double top = Math.Max(0D, quad.Top);
        double right = Math.Min(pageSize.Width, quad.Right);
        double bottom = Math.Min(pageSize.Height, quad.Bottom);
        if (right <= left || bottom <= top) {
            clipped = null;
            return false;
        }

        clipped = new PdfSelectionQuad(
            new PdfSelectionPoint(left, top),
            new PdfSelectionPoint(right, top),
            new PdfSelectionPoint(right, bottom),
            new PdfSelectionPoint(left, bottom));
        return true;
    }

    private static PdfSelectionQuad FromVisualBaseline(
        double startX,
        double startY,
        double endX,
        double endY,
        double normalX,
        double normalY,
        double ascent,
        double descent,
        double pageHeight) {
        return new PdfSelectionQuad(
            ToTopLeft((startX + normalX * ascent, startY + normalY * ascent), pageHeight),
            ToTopLeft((endX + normalX * ascent, endY + normalY * ascent), pageHeight),
            ToTopLeft((endX - normalX * descent, endY - normalY * descent), pageHeight),
            ToTopLeft((startX - normalX * descent, startY - normalY * descent), pageHeight));
    }

    private static PdfSelectionQuad FromImagePlacement(
        PdfReadPage page,
        PdfImagePlacement placement,
        double originX,
        double originY,
        double pageHeight) {
        double e = placement.E + originX;
        double f = placement.F + originY;
        (double X, double Y) bottomLeft = page.TransformPointToVisual(e, f);
        (double X, double Y) bottomRight = page.TransformPointToVisual(placement.A + e, placement.B + f);
        (double X, double Y) topRight = page.TransformPointToVisual(
            placement.A + placement.C + e,
            placement.B + placement.D + f);
        (double X, double Y) topLeft = page.TransformPointToVisual(placement.C + e, placement.D + f);
        return new PdfSelectionQuad(
            ToTopLeft(topLeft, pageHeight),
            ToTopLeft(topRight, pageHeight),
            ToTopLeft(bottomRight, pageHeight),
            ToTopLeft(bottomLeft, pageHeight));
    }

    private static bool TryApplyImageClip(
        PdfReadPage page,
        PdfImagePlacement placement,
        double pageHeight,
        ref PdfSelectionQuad quad) {
        PdfImageClipInfo? clip = placement.Clip;
        if (clip is null) return true;
        if (clip.Width <= 0D || clip.Height <= 0D) return false;
        double sourceHeight = page.GetPageSizeInPoints().Height;
        if (!TryFromUserRectangle(
                page,
                clip.X,
                sourceHeight - (clip.Y + clip.Height),
                clip.X + clip.Width,
                sourceHeight - clip.Y,
                pageHeight,
                out PdfSelectionQuad? clipQuad)) {
            return false;
        }

        const double tolerance = 0.001D;
        if (clipQuad!.Left <= quad.Left + tolerance &&
            clipQuad.Top <= quad.Top + tolerance &&
            clipQuad.Right >= quad.Right - tolerance &&
            clipQuad.Bottom >= quad.Bottom - tolerance) {
            return true;
        }

        // Interaction regions are quadrilateral, while PDF clips may be arbitrary paths.
        // Retain the editable image identity using the intersection of their conservative
        // visual bounds instead of dropping every nonrectangular or inexact clip.
        double left = Math.Max(quad.Left, clipQuad.Left);
        double top = Math.Max(quad.Top, clipQuad.Top);
        double right = Math.Min(quad.Right, clipQuad.Right);
        double bottom = Math.Min(quad.Bottom, clipQuad.Bottom);
        if (right <= left || bottom <= top) return false;
        quad = new PdfSelectionQuad(
            new PdfSelectionPoint(left, top),
            new PdfSelectionPoint(right, top),
            new PdfSelectionPoint(right, bottom),
            new PdfSelectionPoint(left, bottom));
        return true;
    }

    private static PdfSelectionPoint ToTopLeft((double X, double Y) point, double pageHeight) =>
        new PdfSelectionPoint(point.X, pageHeight - point.Y);

    private static string? GetLinkTarget(PdfLinkAnnotation link) {
        if (link.Uri is not null) return link.Uri;
        if (link.DestinationName is not null) return link.DestinationName;
        if (link.NamedAction is not null) return link.NamedAction;
        if (link.RemoteFile is not null) return link.RemoteDestinationName is null
            ? link.RemoteFile
            : link.RemoteFile + "#" + link.RemoteDestinationName;
        return link.DestinationPageNumber.HasValue
            ? "page:" + link.DestinationPageNumber.Value.ToString(CultureInfo.InvariantCulture)
            : null;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}

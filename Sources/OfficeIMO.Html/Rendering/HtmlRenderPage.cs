using System.Collections.ObjectModel;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// One continuous or paged HTML render surface in CSS-pixel coordinates.
/// </summary>
public sealed partial class HtmlRenderPage {
    // Flattened when first read: pagination and page margins rebuild a page before anyone reads its leaves.
    private ReadOnlyCollection<HtmlRenderVisual>? _visuals;
    private ReadOnlyCollection<HtmlRenderVisual> _scene;
    private readonly OfficeFontFaceCollection _fonts;
    private readonly HtmlCssRunningStringPageContext? _runningStrings;

    internal HtmlRenderPage(
        int pageNumber,
        double width,
        double height,
        IEnumerable<HtmlRenderVisual> visuals,
        string? pageName = null,
        OfficeFontFaceCollection? fonts = null,
        HtmlCssRunningStringPageContext? runningStrings = null,
        HtmlRenderMargins? margins = null,
        HtmlRenderPrintProductionSettings? printProduction = null) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(pageNumber);

        if (width <= 0D || height <= 0D || double.IsNaN(width) || double.IsNaN(height) || double.IsInfinity(width) || double.IsInfinity(height)) {
            throw new ArgumentOutOfRangeException(nameof(width), "Rendered page dimensions must be finite positive numbers.");
        }

        PageNumber = pageNumber;
        Width = width;
        Height = height;
        Margins = margins ?? HtmlRenderMargins.All(0D);
        PageName = pageName == null || string.IsNullOrWhiteSpace(pageName) ? null : pageName.Trim();
        PrintProduction = printProduction;
        _scene = new List<HtmlRenderVisual>(visuals ?? throw new ArgumentNullException(nameof(visuals)))
            .OrderBy(item => item.PaintOrder)
            .ToList()
            .AsReadOnly();
        // The renderer passes one operation-scoped snapshot to every page. Public access still clones it.
        _fonts = fonts ?? new OfficeFontFaceCollection();
        _runningStrings = runningStrings;
    }

    /// <summary>One-based page number.</summary>
    public int PageNumber { get; }

    /// <summary>Page width in CSS pixels.</summary>
    public double Width { get; }

    /// <summary>Page height in CSS pixels.</summary>
    public double Height { get; }

    /// <summary>Resolved page margins in CSS pixels.</summary>
    public HtmlRenderMargins Margins { get; }

    /// <summary>CSS named-page identifier selected for this page, or <see langword="null"/> for the generic page master.</summary>
    public string? PageName { get; }

    /// <summary>Resolved CSS bleed and printer-mark contract, when requested for this page.</summary>
    public HtmlRenderPrintProductionSettings? PrintProduction { get; }

    /// <summary>Ordered backend-neutral visuals on this page.</summary>
    public IReadOnlyList<HtmlRenderVisual> Visuals => Volatile.Read(ref _visuals) ?? FlattenScene();

    /// <summary>Ordered backend-neutral scene including paint-neutral semantic ownership groups.</summary>
    public IReadOnlyList<HtmlRenderVisual> Scene => _scene;

    /// <summary>Independent snapshot of scoped font faces used by this page.</summary>
    public OfficeFontFaceCollection Fonts => _fonts.Clone();

    internal HtmlCssRunningStringPageContext? RunningStrings => _runningStrings;

    /// <summary>
    /// Drops the visuals of a page that a file writer has drawn, so a long document does not keep its finished pages.
    /// Only for a render that no caller can read.
    /// </summary>
    internal void ReleaseScene() {
        _scene = Array.AsReadOnly(Array.Empty<HtmlRenderVisual>());
        _visuals = null;
    }

    /// <summary>Whether this page builds the visuals of table rows again on every read.</summary>
    internal bool HasPackedRows => HtmlRenderVisual.ContainsPackedRow(_scene);

    /// <summary>Keeps the visuals of packed rows while the page is painted, because painting finds them again by instance.</summary>
    internal void HoldPackedRows(bool hold) => HtmlRenderVisual.HoldPackedRows(_scene, hold);

    internal HtmlRenderPage WithScene(IEnumerable<HtmlRenderVisual> scene) =>
        new(PageNumber, Width, Height, scene, PageName, _fonts, _runningStrings, Margins, PrintProduction);

    internal HtmlRenderPage WithRunningStrings(HtmlCssRunningStringPageContext runningStrings) =>
        new(PageNumber, Width, Height, _scene, PageName, _fonts, runningStrings, Margins, PrintProduction);

    /// <summary>Creates a dependency-free drawing snapshot for PNG or SVG rendering.</summary>
    public OfficeDrawing CreateDrawing(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var drawing = new OfficeDrawing(Width, Height);
        drawing.Fonts.AddRange(_fonts);
        foreach (HtmlRenderVisual visual in _scene) {
            cancellationToken.ThrowIfCancellationRequested();
            AddVisual(drawing, visual, Width, Height, _fonts, cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return drawing;
    }

    private ReadOnlyCollection<HtmlRenderVisual> FlattenScene() {
        var flattened = new List<HtmlRenderVisual>(_scene.Count);
        FlattenSemanticGroups(_scene, flattened);
        ReadOnlyCollection<HtmlRenderVisual> visuals = flattened.AsReadOnly();
        if (HasPackedRows) return visuals;
        return Interlocked.CompareExchange(ref _visuals, visuals, null) ?? visuals;
    }

    // Appends leaves directly, so a table page needs no nested iterator per row and cell.
    private static void FlattenSemanticGroups(IReadOnlyList<HtmlRenderVisual> visuals, List<HtmlRenderVisual> leaves) {
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            if (visual is HtmlRenderSemanticGroup semanticGroup) {
                FlattenSemanticGroups(semanticGroup.Visuals, leaves);
            } else if (visual is HtmlRenderLayoutRegion layoutRegion) {
                FlattenSemanticGroups(layoutRegion.Visuals, leaves);
            } else if (visual is HtmlRenderLogicalTextGroup logicalTextGroup) {
                FlattenSemanticGroups(logicalTextGroup.Visuals, leaves);
            } else if (visual is HtmlRenderFormField formField) {
                FlattenSemanticGroups(formField.Visuals, leaves);
            } else {
                leaves.Add(visual);
            }
        }
    }

    private static void AddVisual(
        OfficeDrawing drawing,
        HtmlRenderVisual visual,
        double surfaceWidth,
        double surfaceHeight,
        OfficeFontFaceCollection fonts,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (visual is HtmlRenderShape shape) {
            AddShape(drawing, shape, surfaceWidth, surfaceHeight, fonts);
        } else if (visual is HtmlRenderText text && text.Text.Length > 0) {
            if (text.WrappedLines != null) {
                foreach (HtmlRenderText fragment in text.GetWrappedPaintFragments()) {
                    AddVisual(drawing, fragment, surfaceWidth, surfaceHeight, fonts, cancellationToken);
                }
                return;
            }
            // Positioned overlays can sit outside the page while normal flow
            // stays unchanged. Drawing's public text API requires containment;
            // retain partial paint through a viewport clip and omit paint that
            // cannot intersect it instead of rejecting a valid HTML snapshot.
            if (text.X >= surfaceWidth || text.X + Math.Max(text.Width, text.TextPaintWidth ?? text.Width) <= 0D
                || text.Y - text.PaintTopOverflow >= surfaceHeight || text.Y + text.Height <= 0D) return;
            if (text.Outline is { BeforeFill: true } behind) {
                AddVisual(drawing, text.WithOutlineOnly(behind), surfaceWidth, surfaceHeight, fonts, cancellationToken);
                AddVisual(drawing, text.WithOutlineOnly(null), surfaceWidth, surfaceHeight, fonts, cancellationToken);
                return;
            }
            if (text.X < 0D || text.Y < 0D || text.X + text.Width > surfaceWidth || text.Y + text.Height > surfaceHeight) {
                AddClipGroup(drawing, new HtmlRenderClipGroup(0D, 0D, surfaceWidth, surfaceHeight,
                    true, true, new[] { text }, text.PaintOrder, text.Source), surfaceWidth, surfaceHeight, fonts, cancellationToken);
                return;
            }
            string drawingText = text.PreparedShaping == null && text.BidiVisualOrderResolved && !text.PreservesPaintedGlyphs
                ? "\u202D" + text.Text + "\u202C"
                : text.Text;
            if (text.TextAdvanceWidth.HasValue) {
                drawing.AddPositionedText(
                    drawingText,
                    text.X,
                    text.Y,
                    text.Width,
                    text.Height,
                    text.Font,
                    text.Color,
                    text.Alignment,
                    text.PaintLineHeight,
                    textAdvanceWidth: text.TextPaintWidth ?? (text.TextAdvanceWidth.Value > 0D ? text.TextAdvanceWidth.Value : text.Width),
                    underlineStyle: text.UnderlineStyle,
                    strikethroughStyle: text.StrikethroughStyle,
                    baseline: text.Baseline,
                    baselineLevel: text.BaselineLevel,
                    baselineScale: text.BaselineScale,
                    baselineOffset: text.BaselineOffset,
                    decorationColor: text.DecorationColor,
                    featureSettings: text.FeatureSettings,
                    fontPalette: text.FontPalette);
            } else if (text.UnderlineStyle != OfficeTextDecorationStyle.None ||
                       text.StrikethroughStyle != OfficeTextDecorationStyle.None ||
                       text.Baseline != OfficeTextBaseline.Normal ||
                       !text.FeatureSettings.IsDefault ||
                       !string.Equals(text.FontPalette, "normal", StringComparison.OrdinalIgnoreCase)) {
                drawing.AddStyledText(
                    drawingText,
                    text.X,
                    text.Y,
                    text.Width,
                    text.Height,
                    text.Font,
                    text.Color,
                    text.Alignment,
                    text.PaintLineHeight,
                    OfficeTextVerticalAlignment.Top,
                    0D,
                    null,
                    null,
                    false,
                    false,
                    false,
                    false,
                    false,
                    null,
                    null,
                    text.UnderlineStyle,
                    text.StrikethroughStyle,
                    text.Baseline,
                    text.BaselineLevel,
                    text.BaselineScale,
                    text.BaselineOffset,
                    text.DecorationColor,
                    text.FeatureSettings,
                    text.FontPalette);
            } else {
                drawing.AddText(drawingText, text.X, text.Y, text.Width, text.Height, text.Font, text.Color, text.Alignment, text.PaintLineHeight);
            }
            drawing.SetLastTextUnsynthesizedStyles(text.UnsynthesizedStyles);
            if (text.PreparedShaping is OfficePreparedTextShaping prepared)
                drawing.MarkLastTextWithPreparedShaping(prepared);
            else if (text.PreservesPaintedGlyphs) drawing.MarkLastTextAsPaintedGlyphs();
            if (text.Outline is { } outline)
                drawing.SetLastTextOutlineStroke(outline.Color, outline.Width, fillSuppressed: text.Color.A == 0);
        } else if (visual is HtmlRenderImage image) {
            if (image.X >= surfaceWidth || image.X + image.Width <= 0D
                || image.Y >= surfaceHeight || image.Y + image.Height <= 0D) return;
            if (image.X < 0D || image.Y < 0D || image.X + image.Width > surfaceWidth || image.Y + image.Height > surfaceHeight) {
                // Retain the authored projection and source crop inside an
                // expanded local buffer, then clip it to the current surface.
                AddClipGroup(drawing, new HtmlRenderClipGroup(0D, 0D, surfaceWidth, surfaceHeight,
                    true, true, new[] { image }, image.PaintOrder, image.Source), surfaceWidth, surfaceHeight, fonts, cancellationToken);
                return;
            }
            var placement = new OfficeImagePlacement(image.X, image.Y, image.Width, image.Height);
            drawing.AddImageShared(image.EncodedBytes, image.ContentType,
                new OfficeImageProjection(placement, image.SourceCrop), image.AltText);
        } else if (visual is HtmlRenderDrawing vector) {
            OfficeTransform transform = OfficeTransform.Scale(
                    vector.Width / vector.InnerDrawing.Width,
                    vector.Height / vector.InnerDrawing.Height)
                .Then(OfficeTransform.Translate(vector.X, vector.Y));
            drawing.AddEffectDrawing(vector.InnerDrawing, transform);
        } else if (visual is HtmlRenderImagePattern imagePattern) {
            OfficeImagePatternLayout pattern = imagePattern.Pattern;
            OfficeImagePlacement area = pattern.Area;
            double left = Math.Max(0D, area.X);
            double top = Math.Max(0D, area.Y);
            double right = Math.Min(drawing.Width, area.X + area.Width);
            double bottom = Math.Min(drawing.Height, area.Y + area.Height);
            if (right <= left || bottom <= top) return;
            // HTML boxes may overflow the current drawing buffer. Crop only
            // the paint area: the authored tile origin and repeat steps keep
            // their phase, including inside translated clip/effect buffers.
            pattern = new OfficeImagePatternLayout(
                new OfficeImagePlacement(left, top, right - left, bottom - top),
                pattern.Tile, pattern.RepeatX, pattern.RepeatY,
                pattern.HorizontalStep, pattern.VerticalStep);
            drawing.AddImagePatternShared(
                imagePattern.EncodedBytes,
                imagePattern.ContentType,
                pattern,
                imagePattern.MaxTileCount);
        } else if (visual is HtmlRenderClipGroup group) {
            AddClipGroup(drawing, group, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        } else if (visual is HtmlRenderPathClipGroup pathClipGroup) {
            AddPathClipGroup(drawing, pathClipGroup, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        } else if (visual is HtmlRenderEffectGroup effectGroup) {
            AddEffectGroup(drawing, effectGroup, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        } else if (visual is HtmlRenderSemanticGroup semanticGroup) {
            foreach (HtmlRenderVisual child in semanticGroup.Visuals) AddVisual(drawing, child, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        } else if (visual is HtmlRenderLayoutRegion layoutRegion) {
            foreach (HtmlRenderVisual child in layoutRegion.Visuals) AddVisual(drawing, child, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        } else if (visual is HtmlRenderLogicalTextGroup logicalTextGroup) {
            foreach (HtmlRenderVisual child in logicalTextGroup.Visuals) AddVisual(drawing, child, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        } else if (visual is HtmlRenderFormField formField) {
            foreach (HtmlRenderVisual child in formField.Visuals) AddVisual(drawing, child, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        }
    }

    private static void AddShape(
        OfficeDrawing drawing,
        HtmlRenderShape visual,
        double surfaceWidth,
        double surfaceHeight,
        OfficeFontFaceCollection fonts) {
        OfficeShape shape = visual.InnerShape.Clone();
        // A canvas backdrop owns the complete last raster pixel even when content layout
        // produces a fractional page size. Ordinary boxes retain fractional area coverage.
        if ((visual.Source == "render-surface" || visual.Source == "render-root-background") &&
            visual.X == 0D && visual.Y == 0D && shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Width == surfaceWidth && shape.Height == surfaceHeight &&
            shape.StrokeWidth == 0D && shape.FillGradient == null && shape.FillRadialGradient == null &&
            shape.ClipPath == null && (shape.Transform == null || shape.Transform.Value.Equals(OfficeTransform.Identity))) {
            var backdrop = OfficeShape.Rectangle(Math.Ceiling(surfaceWidth), Math.Ceiling(surfaceHeight));
            backdrop.FillColor = shape.FillColor;
            backdrop.FillOpacity = shape.FillOpacity;
            backdrop.StrokeWidth = 0D;
            drawing.AddShapeForClippedRendering(backdrop, 0D, 0D);
            return;
        }
        if (visual.X >= 0D &&
            visual.Y >= 0D &&
            visual.X + shape.Width <= surfaceWidth &&
            visual.Y + shape.Height <= surfaceHeight) {
            drawing.AddShape(shape, visual.X, visual.Y);
            return;
        }

        double right = visual.X + shape.Width;
        double bottom = visual.Y + shape.Height;
        if (right <= 0D ||
            bottom <= 0D ||
            visual.X >= surfaceWidth ||
            visual.Y >= surfaceHeight) {
            return;
        }

        double minimumLeft = Math.Min(0D, visual.X);
        double minimumTop = Math.Min(0D, visual.Y);
        double shiftX = -minimumLeft;
        double shiftY = -minimumTop;
        double nestedWidth =
            Math.Max(surfaceWidth, right) - minimumLeft;
        double nestedHeight =
            Math.Max(surfaceHeight, bottom) - minimumTop;
        var nested = new OfficeDrawing(
            Math.Max(0.01D, nestedWidth),
            Math.Max(0.01D, nestedHeight));
        nested.Fonts.AddRange(fonts);
        nested.AddShape(
            shape,
            visual.X + shiftX,
            visual.Y + shiftY);
        drawing.AddClippedDrawing(
            nested,
            0D,
            0D,
            OfficeClipPath.Rectangle(surfaceWidth, surfaceHeight),
            -shiftX,
            -shiftY);
    }

    private static void AddEffectGroup(
        OfficeDrawing drawing,
        HtmlRenderEffectGroup group,
        double surfaceWidth,
        double surfaceHeight,
        OfficeFontFaceCollection fonts,
        CancellationToken cancellationToken) {
        var bounds = ResolveDrawingBufferBounds(group.Visuals, surfaceWidth, surfaceHeight, fonts, cancellationToken);
        double minimumLeft = bounds.Left;
        double minimumTop = bounds.Top;
        double shiftX = -minimumLeft;
        double shiftY = -minimumTop;
        double nestedWidth = bounds.Right - minimumLeft;
        double nestedHeight = bounds.Bottom - minimumTop;
        var nested = new OfficeDrawing(Math.Max(0.01D, nestedWidth), Math.Max(0.01D, nestedHeight));
        nested.Fonts.AddRange(fonts);
        foreach (HtmlRenderVisual child in group.Visuals) {
            cancellationToken.ThrowIfCancellationRequested();
            AddVisual(nested, shiftX == 0D && shiftY == 0D ? child : child.Translate(shiftX, shiftY, child.PaintOrder),
                nested.Width, nested.Height, fonts, cancellationToken);
        }
        // The child buffer has a positive origin; restore its authored local
        // coordinates before applying the effect in the destination space.
        OfficeTransform placement = OfficeTransform.Translate(minimumLeft, minimumTop).Then(group.Transform);
        if (group.Effects is not { CompositesAsGroup: true } effects) {
            drawing.AddEffectDrawing(nested, placement, group.Opacity);
            return;
        }
        OfficeDrawingSoftMask? mask = null;
        if (effects.Mask != null) {
            // The mask shares the buffer of the content, so both keep their relative position.
            var maskDrawing = new OfficeDrawing(nested.Width, nested.Height);
            foreach (HtmlRenderVisual visual in effects.Mask) AddVisual(maskDrawing, visual.Translate(shiftX, shiftY, visual.PaintOrder), nested.Width, nested.Height, fonts, cancellationToken);
            mask = new OfficeDrawingSoftMask(maskDrawing, OfficeSoftMaskMode.Luminosity, null, OfficeColor.Transparent, OfficeSoftMaskLuminosityStandard.PdfDeviceRgb);
        }
        drawing.AddEffectDrawing(nested, placement, effects.BlendMode, mask, group.Opacity);
    }

    private static void AddClipGroup(
        OfficeDrawing drawing,
        HtmlRenderClipGroup group,
        double surfaceWidth,
        double surfaceHeight,
        OfficeFontFaceCollection fonts,
        CancellationToken cancellationToken) {
        double left = group.ClipHorizontal ? Math.Max(0D, group.ClipX) : 0D;
        double top = group.ClipVertical ? Math.Max(0D, group.ClipY) : 0D;
        double right = group.ClipHorizontal ? Math.Min(surfaceWidth, group.ClipX + group.ClipWidth) : surfaceWidth;
        double bottom = group.ClipVertical ? Math.Min(surfaceHeight, group.ClipY + group.ClipHeight) : surfaceHeight;
        if (right <= left + 0.0001D || bottom <= top + 0.0001D) return;

        var bounds = ResolveDrawingBufferBounds(group.Visuals, surfaceWidth, surfaceHeight, fonts, cancellationToken, authoredClip: group);
        double minimumLeft = bounds.Left;
        double minimumTop = bounds.Top;
        double shiftX = -minimumLeft;
        double shiftY = -minimumTop;
        double nestedWidth = bounds.Right - minimumLeft;
        double nestedHeight = bounds.Bottom - minimumTop;
        var nested = new OfficeDrawing(Math.Max(0.01D, nestedWidth), Math.Max(0.01D, nestedHeight));
        nested.Fonts.AddRange(fonts);
        foreach (HtmlRenderVisual child in group.Visuals) {
            cancellationToken.ThrowIfCancellationRequested();
            AddVisual(nested, shiftX == 0D && shiftY == 0D ? child : child.Translate(shiftX, shiftY, child.PaintOrder),
                nested.Width, nested.Height, fonts, cancellationToken);
        }
        drawing.AddClippedDrawing(
            nested,
            left,
            top,
            OfficeClipPath.Rectangle(right - left, bottom - top),
            -left - shiftX,
            -top - shiftY);
    }

    private static void AddPathClipGroup(
        OfficeDrawing drawing,
        HtmlRenderPathClipGroup group,
        double surfaceWidth,
        double surfaceHeight,
        OfficeFontFaceCollection fonts,
        CancellationToken cancellationToken) {
        var bounds = ResolveDrawingBufferBounds(group.Visuals, surfaceWidth, surfaceHeight, fonts, cancellationToken, authoredClip: group);
        double minimumLeft = bounds.Left;
        double minimumTop = bounds.Top;
        double shiftX = -minimumLeft;
        double shiftY = -minimumTop;
        double nestedWidth = bounds.Right - minimumLeft;
        double nestedHeight = bounds.Bottom - minimumTop;
        var nested = new OfficeDrawing(Math.Max(0.01D, nestedWidth), Math.Max(0.01D, nestedHeight));
        nested.Fonts.AddRange(fonts);
        foreach (HtmlRenderVisual child in group.Visuals) {
            cancellationToken.ThrowIfCancellationRequested();
            AddVisual(nested, shiftX == 0D && shiftY == 0D ? child : child.Translate(shiftX, shiftY, child.PaintOrder),
                nested.Width, nested.Height, fonts, cancellationToken);
        }
        drawing.AddClippedDrawingForRendering(nested, group.ClipX, group.ClipY, group.ClipPath,
            -group.ClipX - shiftX, -group.ClipY - shiftY);
    }

    private static double MaximumRight(IEnumerable<HtmlRenderVisual> visuals) => visuals
        .Select(visual => visual is HtmlRenderClipGroup clipGroup
            ? Math.Max(visual.X + visual.Width, MaximumRight(clipGroup.Visuals))
            : visual is HtmlRenderPathClipGroup pathClipGroup
                ? Math.Max(visual.X + visual.Width, MaximumRight(pathClipGroup.Visuals))
            : visual is HtmlRenderEffectGroup effectGroup
                ? Math.Max(visual.X + visual.Width, MaximumRight(effectGroup.Visuals))
            : visual is HtmlRenderSemanticGroup semanticGroup
                ? Math.Max(visual.X + visual.Width, MaximumRight(semanticGroup.Visuals))
            : visual is HtmlRenderLayoutRegion layoutRegion
                ? Math.Max(visual.X + visual.Width, MaximumRight(layoutRegion.Visuals))
            : visual is HtmlRenderLogicalTextGroup logicalTextGroup
                ? Math.Max(visual.X + visual.Width, MaximumRight(logicalTextGroup.Visuals))
                : visual.X + (visual is HtmlRenderText text
                    ? Math.Max(text.Width, text.TextPaintWidth ?? text.TextAdvanceWidth ?? text.Width)
                    : visual.Width))
        .DefaultIfEmpty(0.01D)
        .Max();

    private static double MaximumBottom(IEnumerable<HtmlRenderVisual> visuals) => visuals
        .Select(visual => visual is HtmlRenderClipGroup clipGroup
            ? Math.Max(visual.Y + visual.Height, MaximumBottom(clipGroup.Visuals))
            : visual is HtmlRenderPathClipGroup pathClipGroup
                ? Math.Max(visual.Y + visual.Height, MaximumBottom(pathClipGroup.Visuals))
            : visual is HtmlRenderEffectGroup effectGroup
                ? Math.Max(visual.Y + visual.Height, MaximumBottom(effectGroup.Visuals))
            : visual is HtmlRenderSemanticGroup semanticGroup
                ? Math.Max(visual.Y + visual.Height, MaximumBottom(semanticGroup.Visuals))
            : visual is HtmlRenderLayoutRegion layoutRegion
                ? Math.Max(visual.Y + visual.Height, MaximumBottom(layoutRegion.Visuals))
            : visual is HtmlRenderLogicalTextGroup logicalTextGroup
                ? Math.Max(visual.Y + visual.Height, MaximumBottom(logicalTextGroup.Visuals))
                : visual.Y + visual.Height)
        .DefaultIfEmpty(0.01D)
        .Max();

    private static double MinimumLeft(IEnumerable<HtmlRenderVisual> visuals) => visuals
        .Select(visual => visual is HtmlRenderClipGroup clipGroup
            ? Math.Min(visual.X, MinimumLeft(clipGroup.Visuals))
            : visual is HtmlRenderPathClipGroup pathClipGroup
                ? Math.Min(visual.X, MinimumLeft(pathClipGroup.Visuals))
                : visual is HtmlRenderEffectGroup effectGroup
                    ? Math.Min(visual.X, MinimumLeft(effectGroup.Visuals))
                : visual is HtmlRenderSemanticGroup semanticGroup
                    ? Math.Min(visual.X, MinimumLeft(semanticGroup.Visuals))
                : visual is HtmlRenderLayoutRegion layoutRegion
                    ? Math.Min(visual.X, MinimumLeft(layoutRegion.Visuals))
                : visual is HtmlRenderLogicalTextGroup logicalTextGroup
                    ? Math.Min(visual.X, MinimumLeft(logicalTextGroup.Visuals))
                    : visual.X)
        .DefaultIfEmpty(0D)
        .Min();

    private static double MinimumTop(IEnumerable<HtmlRenderVisual> visuals) => visuals
        .Select(visual => visual is HtmlRenderClipGroup clipGroup
            ? Math.Min(visual.Y, MinimumTop(clipGroup.Visuals))
            : visual is HtmlRenderPathClipGroup pathClipGroup
                ? Math.Min(visual.Y, MinimumTop(pathClipGroup.Visuals))
                : visual is HtmlRenderEffectGroup effectGroup
                    ? Math.Min(visual.Y, MinimumTop(effectGroup.Visuals))
                : visual is HtmlRenderSemanticGroup semanticGroup
                    ? Math.Min(visual.Y, MinimumTop(semanticGroup.Visuals))
                : visual is HtmlRenderLayoutRegion layoutRegion
                    ? Math.Min(visual.Y, MinimumTop(layoutRegion.Visuals))
                : visual is HtmlRenderLogicalTextGroup logicalTextGroup
                    ? Math.Min(visual.Y, MinimumTop(logicalTextGroup.Visuals))
                    : visual is HtmlRenderText text ? text.Y - text.PaintTopOverflow : visual.Y)
        .DefaultIfEmpty(0D)
        .Min();
}

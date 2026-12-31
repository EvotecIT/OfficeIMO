using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock ApplyElementPaintEffects(
        HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        double containingWidth,
        IElement element,
        out bool createsStackingContext) =>
        ApplyPaintEffects(block, ColumnFragmentPaintStyle(element, style), containingWidth, HtmlRenderStyleResolver.DescribeSource(element), out createsStackingContext, style.Clip != "auto" ? GetSemanticNodeId(element) : null,
            element, element.ParentElement);

    private HtmlRenderFlowBlock ApplyPaintEffects(
        HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        double containingWidth,
        string source,
        out bool createsStackingContext,
        int? legacyClipOwnerNodeId = null,
        IElement? element = null,
        IElement? parent = null) {
        createsStackingContext = false;
        if (style.UnsupportedOpacity.Length > 0) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.OpacityValueUnsupported,
                "A CSS opacity value used the opaque fallback.",
                OfficeDiagnosticSeverity.Warning,
                source,
                "opacity=" + style.UnsupportedOpacity,
                OfficeConversionLossKind.Omission);
        }

        bool hasTransform = style.UsedTransform != "none";
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double boxHeight = Math.Max(0.01D, block.Height - style.MarginTop - style.MarginBottom);
        HtmlCssResolvedClipPath? legacyClip = null;
        if (style.Clip != "auto" && !HtmlCssLegacyClipParser.TryResolve(
                style.Clip, boxWidth, boxHeight, style.Font.Size, _styleResolver.RootFontSize,
                CssViewportWidth,
                CssViewportHeight,
                style.ContainerUnitWidth ?? double.NaN, style.ContainerUnitHeight ?? double.NaN,
                out legacyClip, style.CharacterAdvance)) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ClipValueUnsupported,
                "An applicable CSS clip value used no clipping.", OfficeDiagnosticSeverity.Warning,
                source, "clip=" + style.Clip, OfficeConversionLossKind.Omission);
        }
        HtmlCssResolvedClipPath? clipPath = null;
        bool hasClipPath = style.ClipPath != "none";
        if (hasClipPath && !HtmlCssClipPathParser.TryResolve(
                style.ClipPath,
                boxWidth,
                boxHeight,
                style.Font.Size,
                _styleResolver.RootFontSize,
                CssViewportWidth,
                CssViewportHeight,
                style.ContainerUnitWidth ?? double.NaN,
                style.ContainerUnitHeight ?? double.NaN,
                style,
                out clipPath,
                out string clipDetail, style.CharacterAdvance)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.ClipPathValueUnsupported,
                "A CSS clip-path value used no clipping.",
                OfficeDiagnosticSeverity.Warning,
                source,
                clipDetail,
                OfficeConversionLossKind.Omission);
            hasClipPath = false;
        }
        OfficeTransform transform = OfficeTransform.Identity;
        HtmlMatrix3D? spatial = null;
        if (hasTransform) {
            if (!TryParsePaintTransform(style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight,
                    out transform, out spatial, out string detail, out bool retainedScale)) {
                _diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.TransformValueUnsupported,
                    retainedScale
                        ? "An unsupported CSS transform was omitted while the individual scale was retained."
                        : "A CSS transform or transform-origin value used the identity fallback.",
                    OfficeDiagnosticSeverity.Warning,
                    source,
                    detail,
                    OfficeConversionLossKind.Omission);
                hasTransform = retainedScale;
            }
        }

        bool hasOpacity = style.OpacityWasSpecified && style.UnsupportedOpacity.Length == 0 && style.Opacity < 1D;
        HtmlRenderGroupEffects? groupEffects = ResolveGroupEffects(element, parent, style, spatial, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, source);
        createsStackingContext = hasTransform || hasOpacity || hasClipPath || style.HasGroupEffects || groupEffects?.ThreeD?.BackfaceHidden == true;
        if ((!createsStackingContext && legacyClip == null) || (block.Visuals.Count == 0 && legacyClip == null)) return block;
        IReadOnlyList<HtmlRenderVisual> effectVisuals = createsStackingContext || legacyClip != null
            ? ReplaceDescendantFormFieldsForPaintEffect(
                block.Visuals,
                hasTransform ? "ancestor-transform=" + source
                    : hasOpacity ? "ancestor-opacity=" + style.Opacity.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    : hasClipPath ? "ancestor-clip-path=" + style.ClipPath
                    : legacyClip != null ? "ancestor-clip=" + style.Clip
                    : "ancestor-paint-effect=" + source)
            : block.Visuals;
        effectVisuals = AddFilterGroup(effectVisuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, source);
        if (createsStackingContext && groupEffects?.CompositesAsGroup != true) effectVisuals = IsolateBlending(effectVisuals, source);
        bool dividedClip = clipPath != null && element != null && style.BoxDecorationBreak != "clone"
            && TryGetColumnSourceFragment(element, out _);
        if (dividedClip) {
            effectVisuals = new[] { CreateDividedClipPath(element!, block, effectVisuals, style, boxWidth, boxHeight, source) };
        } else if (clipPath != null) {
            double rootFontSize = _styleResolver.RootFontSize, viewportWidth = CssViewportWidth, viewportHeight = CssViewportHeight;
            effectVisuals = new[] {
                new HtmlRenderPathClipGroup(
                    style.MarginLeft + clipPath.X,
                    style.MarginTop + clipPath.Y,
                    clipPath.ClipPath,
                    effectVisuals,
                    0,
                    source) {
                    ClonedPath = style.BoxDecorationBreak == "clone"
                        ? new HtmlRenderClonedClipPath(height => HtmlCssClipPathParser.TryResolve(style.ClipPath, boxWidth, height,
                            style.Font.Size, rootFontSize, viewportWidth, viewportHeight,
                            style.ContainerUnitWidth ?? double.NaN, style.ContainerUnitHeight ?? double.NaN,
                            style, out HtmlCssResolvedClipPath? part, out _, style.CharacterAdvance) ? part : null,
                            style.MarginLeft, style.MarginTop, boxWidth, boxHeight) : null
                }
            };
        }
        if (legacyClip != null) {
            effectVisuals = new[] {
                new HtmlRenderClipGroup(style.MarginLeft + legacyClip.X, style.MarginTop + legacyClip.Y,
                    legacyClip.ClipPath.Width, legacyClip.ClipPath.Height, true, true,
                    effectVisuals, 0, source, legacyClipOwnerNodeId: legacyClipOwnerNodeId)
            };
        }
        if (hasTransform || hasOpacity || groupEffects != null) {
            effectVisuals = new[] {
                new HtmlRenderEffectGroup(
                    0D,
                    0D,
                    Math.Max(0.01D, block.Width),
                    Math.Max(0.01D, block.Height),
                    transform,
                    hasOpacity ? style.Opacity : 1D,
                    effectVisuals,
                    0,
                    source,
                    effects: groupEffects)
                    .WithTransformedBox(CreateTransformedBox(element, parent, style, transform, groupEffects,
                        style.MarginLeft, style.MarginTop, boxWidth, boxHeight,
                        repeatsTableGroups: block.ContinuationGroups.Count > 0 || block.TrailingGroups.Count > 0))
            };
        }
        // A visible fixed-height box keeps its CSS flow height, but translated
        // overflowing children still need pages on which they can be painted.
        double pagedPaintExtent = block.PagedPaintExtent;
        double pagedBreakTranslation = 0D;
        if (_options.Mode == HtmlRenderMode.Paged && block.PagedPaintExtent > block.Height + 0.0001D
            && TryGetVerticalPaintTranslation(transform, out double translation) && translation > 0D) {
            pagedPaintExtent = Math.Max(pagedPaintExtent, MaximumScrollBottom(effectVisuals));
            pagedBreakTranslation = translation;
        }
        // The clip path wraps the completed box. Its descendants may have
        // reported overflow before this boundary was available.
        if (_options.Mode == HtmlRenderMode.Paged && clipPath != null && !dividedClip && pagedPaintExtent > block.Height) {
            var bounds = transform.TransformRectangleBounds(style.MarginLeft + clipPath.X, style.MarginTop + clipPath.Y,
                clipPath.ClipPath.Width, clipPath.ClipPath.Height);
            pagedPaintExtent = Math.Max(block.Height, Math.Min(pagedPaintExtent, bounds.Bottom));
        }
        return block.WithVisuals(effectVisuals, pagedPaintExtent == block.PagedPaintExtent ? null : pagedPaintExtent, pagedBreakTranslation);
    }

    private IReadOnlyList<HtmlRenderVisual> ReplaceDescendantFormFieldsForPaintEffect(
        IReadOnlyList<HtmlRenderVisual> visuals,
        string detail) {
        var replaced = new List<HtmlRenderVisual>(visuals.Count);
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderFormField field) {
                ReportTransformedFormFieldFallback(field.Source ?? "form-control", detail);
                replaced.AddRange(field.Visuals);
                continue;
            }

            IReadOnlyList<HtmlRenderVisual>? children = GetGroupChildren(visual);
            if (children == null) {
                replaced.Add(visual);
                continue;
            }

            IReadOnlyList<HtmlRenderVisual> transformedChildren = ReplaceDescendantFormFieldsForPaintEffect(children, detail);
            replaced.Add(CloneGroupWithChildren(visual, transformedChildren));
        }
        return replaced;
    }

    private IReadOnlyList<HtmlRenderVisual> ApplyInlineElementPaintEffects(
        IElement element,
        HtmlRenderBoxStyle style,
        InlineContainingRect? bounds,
        IReadOnlyList<HtmlRenderVisual> visuals,
        bool decorate = true) {
        if (bounds == null) return visuals;
        style = ColumnFragmentPaintStyle(element, style);
        IReadOnlyList<HtmlRenderVisual> decoratedVisuals = decorate
            ? ApplyInlineBoxDecoration(element, style, bounds, visuals) : visuals;
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        if (style.UnsupportedOpacity.Length > 0) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.OpacityValueUnsupported,
                "A CSS opacity value used the opaque fallback.",
                OfficeDiagnosticSeverity.Warning,
                source,
                "opacity=" + style.UnsupportedOpacity);
        }

        HtmlCssResolvedClipPath? clipPath = null;
        bool hasClipPath = style.ClipPath != "none";
        if (hasClipPath && !HtmlCssClipPathParser.TryResolve(
                style.ClipPath,
                bounds.Width,
                bounds.Height,
                style.Font.Size,
                _styleResolver.RootFontSize,
                CssViewportWidth,
                CssViewportHeight,
                style.ContainerUnitWidth ?? double.NaN,
                style.ContainerUnitHeight ?? double.NaN,
                style,
                out clipPath,
                out string clipDetail, style.CharacterAdvance)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.ClipPathValueUnsupported,
                "A CSS clip-path value used no clipping.",
                OfficeDiagnosticSeverity.Warning,
                source,
                clipDetail,
                OfficeConversionLossKind.Omission);
            hasClipPath = false;
        }

        OfficeTransform transform = OfficeTransform.Identity;
        bool hasTransform = style.UsedTransform != "none";
        HtmlMatrix3D? spatial = null;
        if (hasTransform && !TryParsePaintTransform(style, bounds.X, bounds.Y, bounds.Width, bounds.Height,
                out transform, out spatial, out string transformDetail, out bool retainedScale)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.TransformValueUnsupported,
                retainedScale
                    ? "An unsupported CSS transform was omitted while the individual scale was retained."
                    : "A CSS transform or transform-origin value used the identity fallback.",
                OfficeDiagnosticSeverity.Warning,
                source,
                transformDetail);
            hasTransform = retainedScale;
        }

        bool hasOpacity = style.OpacityWasSpecified && style.UnsupportedOpacity.Length == 0 && style.Opacity < 1D;
        HtmlRenderGroupEffects? groupEffects = ResolveGroupEffects(element, element.ParentElement, style, spatial, bounds.X, bounds.Y, bounds.Width, bounds.Height, source);
        if (!hasTransform && !hasOpacity && !hasClipPath && !style.HasGroupEffects && groupEffects?.ThreeD?.BackfaceHidden != true) return decoratedVisuals;
        IReadOnlyList<HtmlRenderVisual> effectVisuals = ReplaceDescendantFormFieldsForPaintEffect(
            decoratedVisuals,
            hasTransform ? "ancestor-transform=" + source
                : hasOpacity ? "ancestor-opacity=" + style.Opacity.ToString(System.Globalization.CultureInfo.InvariantCulture)
                : hasClipPath ? "ancestor-clip-path=" + style.ClipPath
                : "ancestor-paint-effect=" + source);
        effectVisuals = AddFilterGroup(effectVisuals, style, bounds.X, bounds.Y, bounds.Width, bounds.Height, source);
        if (groupEffects?.CompositesAsGroup != true) effectVisuals = IsolateBlending(effectVisuals, source);
        if (clipPath != null) {
            effectVisuals = new[] {
                new HtmlRenderPathClipGroup(
                    bounds.X + clipPath.X,
                    bounds.Y + clipPath.Y,
                    clipPath.ClipPath,
                    effectVisuals,
                    0,
                    source)
            };
        }
        if (!hasTransform && !hasOpacity && groupEffects == null) return effectVisuals;
        return new[] {
            new HtmlRenderEffectGroup(
                bounds.X,
                bounds.Y,
                bounds.Width,
                bounds.Height,
                transform,
                hasOpacity ? style.Opacity : 1D,
                effectVisuals,
                0,
                source,
                effects: groupEffects)
                .WithTransformedBox(CreateTransformedBox(element, element.ParentElement, style, transform, groupEffects,
                    bounds.X, bounds.Y, bounds.Width, bounds.Height))
        };
    }

    private HtmlRenderTransformedBox? CreateTransformedBox(IElement? element, IElement? parent, HtmlRenderBoxStyle style,
        OfficeTransform transform, HtmlRenderGroupEffects? effects, double boxX, double boxY, double boxWidth, double boxHeight,
        bool repeatsTableGroups = false) {
        if (_options.Mode != HtmlRenderMode.Paged) return null;
        // Moving or widening a box looks the same for the whole box and its parts.
        bool dividesBeforeMoving = false;
        if (effects?.ThreeD == null && transform.M21 == 0D && TryGetVerticalPaintTranslation(transform, out double moved)) {
            // Repeated headers and footers keep their place beside the rows when each part moves as one.
            // A part that would leave the page margin is divided after the move instead, so that no text is lost.
            HtmlRenderMargins margins = _activePageGeometry.Margins;
            dividesBeforeMoving = repeatsTableGroups && Math.Abs(moved) > 0.0001D && moved <= margins.Bottom && -moved <= margins.Top;
            if (!dividesBeforeMoving) return null;
        }
        // Page fragments outlive layout. Keep the resolved units and plane, without the layout engine.
        HtmlCssTransformLengths lengths = TransformLengths(style);
        HtmlRenderGroup3D? plane = effects?.ThreeD;
        return new HtmlRenderTransformedBox((x, y, height) => {
            OfficeTransform part = OfficeTransform.Identity;
            HtmlMatrix3D? spatial = null;
            if (style.UsedTransform != "none") TryParsePaintTransform(lengths, style, x, y, boxWidth, height, out part, out spatial, out _, out _);
            if (plane == null) return (part, null);
            HtmlMatrix3D? perspective = null;
            if (style.TransformAppliesToBox && style.BoxEffects?.Perspective is { } distance)
                HtmlCssTransformParser.TryCreatePerspective(distance, style.BoxEffects.PerspectiveOrigin, x, y, boxWidth, height, lengths, out perspective);
            return (part, plane with { Transform = spatial, Perspective = perspective });
        }, boxX, boxY, boxHeight) { DividesBeforeMoving = dividesBeforeMoving };
    }

    private bool TryParsePaintTransform(
        HtmlRenderBoxStyle style,
        double boxX,
        double boxY,
        double boxWidth,
        double boxHeight,
        out OfficeTransform transform,
        out HtmlMatrix3D? spatial,
        out string detail,
        out bool retainedScale) =>
        TryParsePaintTransform(TransformLengths(style), style, boxX, boxY, boxWidth, boxHeight, out transform, out spatial, out detail, out retainedScale);

    private static bool TryParsePaintTransform(HtmlCssTransformLengths lengths, HtmlRenderBoxStyle style,
        double boxX, double boxY, double boxWidth, double boxHeight, out OfficeTransform transform,
        out HtmlMatrix3D? spatial, out string detail, out bool retainedScale) {
        spatial = null;
        double viewportWidth = lengths.ViewportWidth;
        double viewportHeight = lengths.ViewportHeight;
        bool parsed = HtmlCssTransformParser.TryParse(
            style.UsedTransform, style.TransformOrigin, boxX, boxY, boxWidth, boxHeight,
            style.Font.Size, lengths.RootFontSize, viewportWidth, viewportHeight,
            style.ContainerUnitWidth ?? double.NaN, style.ContainerUnitHeight ?? double.NaN,
            out transform, out detail, style.CharacterAdvance);
        retainedScale = false;
        if (!parsed && HtmlCssTransformParser.TryParse3D(style.UsedTransform, style.TransformOrigin, boxX, boxY, boxWidth, boxHeight, lengths, out HtmlMatrix3D matrix)) {
            // Without perspective the box stays a parallelogram, which every output draws directly.
            if (!matrix.TryGetAffine(out transform)) transform = OfficeTransform.Identity;
            spatial = matrix;
            return true;
        }
        if (parsed || style.UsedIndividualScale == "none") return parsed;
        retainedScale = HtmlCssTransformParser.TryParse(
            style.UsedIndividualScale, style.TransformOrigin, boxX, boxY, boxWidth, boxHeight,
            style.Font.Size, lengths.RootFontSize, viewportWidth, viewportHeight,
            style.ContainerUnitWidth ?? double.NaN, style.ContainerUnitHeight ?? double.NaN,
            out OfficeTransform scaleTransform, out _, style.CharacterAdvance);
        transform = retainedScale ? scaleTransform : OfficeTransform.Identity;
        return false;
    }

    private IReadOnlyList<HtmlRenderVisual> ApplyInlineBoxDecoration(
        IElement element,
        HtmlRenderBoxStyle style,
        InlineContainingRect bounds,
        IReadOnlyList<HtmlRenderVisual> content,
        ICollection<HtmlRenderVisual>? deferredOutlines = null) {
        // Replaced images already own their full border box in LayoutImage.
        // Inline envelopes still apply effects, but must not paint a second box.
        if (IsReplacedImageElement(element) || !HasInlineBoxPaint(style) || bounds.Fragments.Count == 0) return content;

        var backgroundsAndBorders = new List<HtmlRenderVisual>();
        var outlines = new List<HtmlRenderVisual>();
        bool clone = string.Equals(style.BoxDecorationBreak, "clone", StringComparison.Ordinal);
        IReadOnlyList<InlineFragmentRect> fragments = OrderFragmentsFromStart(style, bounds.Fragments);
        for (int index = 0; index < fragments.Count; index++) {
            InlineFragmentRect fragment = fragments[index];
            bool includeStartEdge = clone || index == 0 && !bounds.IsContinuation;
            bool includeEndEdge = clone || index == fragments.Count - 1;
            HtmlRenderBoxStyle fragmentStyle = CreateInlineFragmentPaintStyle(style, includeStartEdge, includeEndEdge);
            InlineFragmentRect borderBox = ExpandInlineFragmentToBorderBox(
                fragment, fragmentStyle, includeStartEdge, includeEndEdge);
            int backgroundStart = backgroundsAndBorders.Count;
            int outlineStart = outlines.Count;
            AddBoxPaint(backgroundsAndBorders, fragmentStyle,
                borderBox.X, borderBox.Y, borderBox.Width, borderBox.Height, element);
            AddBoxOutlinePaint(outlines, fragmentStyle,
                borderBox.X, borderBox.Y, borderBox.Width, borderBox.Height, element);
            if (Math.Abs(borderBox.RelativePaintOffsetY) > 0.0001D) {
                RestoreRelativeFlowCoordinates(backgroundsAndBorders, backgroundStart, borderBox.RelativePaintOffsetY);
                RestoreRelativeFlowCoordinates(outlines, outlineStart, borderBox.RelativePaintOffsetY);
            }
        }

        var decorated = new List<HtmlRenderVisual>(backgroundsAndBorders.Count + content.Count + outlines.Count);
        decorated.AddRange(backgroundsAndBorders);
        decorated.AddRange(content);
        if (deferredOutlines == null) decorated.AddRange(outlines);
        else foreach (HtmlRenderVisual outline in outlines) deferredOutlines.Add(outline);
        return decorated;
    }

    private static InlineFragmentRect ExpandInlineFragmentToBorderBox(
        InlineFragmentRect fragment,
        HtmlRenderBoxStyle style,
        bool includeStartEdge,
        bool includeEndEdge) {
        (bool includeLeft, bool includeRight) = ResolvePhysicalInlineEdges(style, includeStartEdge, includeEndEdge);
        double leftInset = includeLeft ? style.BorderLeftWidth + style.PaddingLeft : 0D;
        double rightInset = includeRight ? style.BorderRightWidth + style.PaddingRight : 0D;
        double topInset = style.BorderTopWidth + style.PaddingTop;
        double bottomInset = style.BorderBottomWidth + style.PaddingBottom;
        return new InlineFragmentRect(
            fragment.X - leftInset,
            fragment.Y - topInset,
            fragment.Width + leftInset + rightInset,
            fragment.Height + topInset + bottomInset, fragment.RelativePaintOffsetY);
    }

    private static void RestoreRelativeFlowCoordinates(List<HtmlRenderVisual> visuals, int start, double offsetY) {
        for (int index = start; index < visuals.Count; index++) {
            // Inline decoration bounds already include the run's inset. Rebase
            // only its flow origin, then apply that explicit paint displacement.
            visuals[index] = visuals[index].Translate(0D, -offsetY, visuals[index].PaintOrder)
                .TranslateRelativePaint(0D, offsetY, visuals[index].PaintOrder);
        }
    }

    // Reordering can split a box on one line. In a right-to-left box, the part furthest to the right comes first.
    private static IReadOnlyList<InlineFragmentRect> OrderFragmentsFromStart(HtmlRenderBoxStyle style, IReadOnlyList<InlineFragmentRect> fragments) =>
        fragments.Count < 2 || style.Direction != "rtl" || style.WritingMode != "horizontal-tb" ? fragments
            // A relative offset moves the paint of a part, not the line it belongs to.
            : fragments.GroupBy(static fragment => Math.Round(fragment.Y - fragment.RelativePaintOffsetY, 2))
                .SelectMany(static line => line.OrderByDescending(static fragment => fragment.X)).ToArray();

    // A right-to-left inline box starts with its right edge and ends with its left one.
    private static (bool Left, bool Right) ResolvePhysicalInlineEdges(HtmlRenderBoxStyle style, bool start, bool end) =>
        style.Direction == "rtl" && style.WritingMode == "horizontal-tb" ? (end, start) : (start, end);

    private static HtmlRenderBoxStyle CreateInlineFragmentPaintStyle(
        HtmlRenderBoxStyle source,
        bool includeStartEdge,
        bool includeEndEdge) {
        HtmlRenderBoxStyle style = source.Clone();
        (bool includeLeft, bool includeRight) = ResolvePhysicalInlineEdges(source, includeStartEdge, includeEndEdge);
        HtmlRenderBorderSide left = includeLeft
            ? source.Borders.Left
            : source.Borders.Left.WithStyle("none");
        HtmlRenderBorderSide right = includeRight
            ? source.Borders.Right
            : source.Borders.Right.WithStyle("none");
        style.Borders = new HtmlRenderBorderEdges(source.Borders.Top, right, source.Borders.Bottom, left);
        if (!includeLeft) {
            style.PaddingLeft = 0D;
            style.BorderTopLeftRadius = "0";
            style.BorderBottomLeftRadius = "0";
        }
        if (!includeRight) {
            style.PaddingRight = 0D;
            style.BorderTopRightRadius = "0";
            style.BorderBottomRightRadius = "0";
        }
        return style;
    }
}

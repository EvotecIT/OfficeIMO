using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void RecordNormalFlowPlacement(IElement element, IElement parent, double x, double y, HtmlRenderBoxStyle style) {
        if (RecordsNormalFlowPlacement(element)) StoreNormalFlowPlacement(element, parent, x, y, style.Clone());
    }

    private bool RecordsNormalFlowPlacement(IElement element) =>
        IsFirstColumnSourceFragment(element) || !_normalFlowPlacements.ContainsKey(element);

    /// <summary>Both records keep the caller's snapshot, which nothing changes afterwards; a later change clones it first.</summary>
    private void StoreNormalFlowPlacement(IElement element, IElement parent, double x, double y, HtmlRenderBoxStyle snapshot) {
        if (snapshot.Legend == null && _layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? laidOut) && laidOut.Legend != null) {
            // The layout of a fieldset made room for its legend above the content.
            snapshot = snapshot.Clone();
            snapshot.Legend = laidOut.Legend;
            snapshot.PaddingTop += laidOut.Legend.Excess;
        }
        _normalFlowPlacements[element] = new NormalFlowPlacement(parent, x, y, snapshot);
        _layoutStyles[element] = snapshot;
    }

    private void RemoveNormalFlowTopMargin(IElement element, bool atStart) {
        if (!_normalFlowPlacements.TryGetValue(element, out NormalFlowPlacement? placement)) return;
        HtmlRenderBoxStyle style = placement.Style.Clone();
        style.MarginTop = 0D;
        _normalFlowPlacements[element] = new NormalFlowPlacement(placement.Parent, placement.X, atStart ? 0D : placement.Y, style);
        _layoutStyles[element] = style;
    }

    private PositionedPoint ResolvePositionedStaticPoint(
        PositionedElementRequest request,
        HtmlRenderFlowBlock block,
        double containingWidth,
        double containingHeight,
        bool horizontalInsetResolved,
        bool verticalInsetResolved) {
        if (horizontalInsetResolved && verticalInsetResolved) return PositionedPoint.Zero;
        // The document root has no parent layout. Its alignment applies to
        // its children, while its static position is the initial containing block origin.
        if (IsAbsoluteDocumentRoot(request.Element)) return PositionedPoint.Zero;
        if (_inlineStaticPositions.TryGetValue(request.Element, out InlineStaticPosition? inlinePosition)) {
            double inlineEdgeOffset = HtmlRenderStyleResolver.IsBlockElement(request.Element, request.Style)
                ? StaticEdgeOffset(inlinePosition.FormattingContainer, block) : 0D;
            if (_inlineContainingRects.TryGetValue(request.ContainingBlock, out InlineContainingRect? inlineRect)
                && ReferenceEquals(inlineRect.FormattingContainer, inlinePosition.FormattingContainer)) {
                return new PositionedPoint(inlinePosition.X - inlineRect.X - inlineEdgeOffset, inlinePosition.Y - inlineRect.Y);
            }
            if (TryResolveContentOrigin(inlinePosition.FormattingContainer, request.ContainingBlock, out PositionedPoint inlineContainerOrigin, request.IsViewportFixed)) {
                double inlineX = inlineContainerOrigin.X + inlinePosition.X - inlineEdgeOffset;
                double inlineY = inlineContainerOrigin.Y + inlinePosition.FlowOffset + inlinePosition.Y;
                if (request.IsViewportFixed && _options.Mode != HtmlRenderMode.Paged) {
                    inlineX += ActiveMargins.Left;
                    inlineY += ActiveMargins.Top;
                }
                return new PositionedPoint(inlineX, inlineY);
            }
        }
        if (request.StaticAnchor != null
            && TryResolveContentOrigin(request.StaticAnchor.Parent, request.ContainingBlock, out PositionedPoint parentContentOrigin, request.IsViewportFixed)) {
            double x = parentContentOrigin.X + request.StaticAnchor.X - StaticEdgeOffset(request.StaticAnchor.Parent, block);
            double y = parentContentOrigin.Y + request.StaticAnchor.Y;
            if (request.IsViewportFixed && _options.Mode != HtmlRenderMode.Paged) {
                x += ActiveMargins.Left;
                y += ActiveMargins.Top;
            }
            return new PositionedPoint(x, y);
        }

        if (ReferenceEquals(request.DirectParent, request.ContainingBlock)
            && _layoutStyles.TryGetValue(request.DirectParent, out HtmlRenderBoxStyle? containerStyle)
            && (containerStyle.Display == "flex" || containerStyle.Display == "inline-flex")) {
            return ResolveFlexStaticPoint(request.Style, block, containingWidth, containingHeight, containerStyle, HtmlRenderStyleResolver.DescribeSource(request.DirectParent));
        }
        if (ReferenceEquals(request.DirectParent, request.ContainingBlock)
            && _layoutStyles.TryGetValue(request.DirectParent, out containerStyle)
            && (containerStyle.Display == "grid" || containerStyle.Display == "inline-grid")) {
            return ResolveGridStaticPoint(request.Style, block, containingWidth, containingHeight, containerStyle, _positionedContainingRects.ContainsKey(request.Element),
                IsRightToLeft(containerStyle));
        }

        if (_reportedPositionStaticAnchorFallbacks.Add(request.Element)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.PositionStaticAnchorFallback,
                "An automatic positioned inset used the containing-block start because its static flow anchor was unavailable.",
                OfficeDiagnosticSeverity.Warning,
                HtmlRenderStyleResolver.DescribeSource(request.Element),
                "position=" + request.Style.Position);
        }
        return PositionedPoint.Zero;
    }

    private static bool StartsLinesAtRight(HtmlRenderBoxStyle style) => IsRightToLeft(style) && style.WritingMode == "horizontal-tb";

    /// <summary>In a right-to-left block the static position is that of the right edge of the box.</summary>
    private double StaticEdgeOffset(IElement parent, HtmlRenderFlowBlock block) =>
        _layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? style) && StartsLinesAtRight(style) ? block.Width : 0D;

    /// <summary>
    /// Places an absolutely positioned box as the only item of its flex container.
    /// </summary>
    private PositionedPoint ResolveFlexStaticPoint(
        HtmlRenderBoxStyle style,
        HtmlRenderFlowBlock block,
        double containingWidth,
        double containingHeight,
        HtmlRenderBoxStyle containerStyle,
        string containerSource) {
        bool rightToLeft = IsRightToLeft(containerStyle);
        double contentWidth = Math.Max(0D, containingWidth - containerStyle.PaddingLeft - containerStyle.PaddingRight);
        double contentHeight = Math.Max(0D, containingHeight - AuthoredPaddingTop(containerStyle) - containerStyle.PaddingBottom);
        bool column = containerStyle.FlexDirection == "column" || containerStyle.FlexDirection == "column-reverse";
        bool reverse = containerStyle.FlexDirection == "row-reverse" || containerStyle.FlexDirection == "column-reverse";
        if (rightToLeft && !column) reverse = !reverse;
        string justification = ResolveFlexJustification(containerStyle, column);
        double mainSize = column ? block.Height : block.Width;
        double crossSize = column ? block.Width : block.Height;
        double availableMain = column ? contentHeight : contentWidth;
        double availableCross = column ? contentWidth : contentHeight;
        double mainRemaining = availableMain - mainSize;
        ResolveJustification(
            justification,
            1,
            mainRemaining,
            0D,
            reverse,
            containerSource,
            out double mainStart,
            out _);
        double mainOffset = reverse ? availableMain - mainStart - mainSize : mainStart;
        string alignment = ResolveFlexAlignment(style.AlignSelf, containerStyle.AlignItems);
        double crossOffset = ResolveStaticCrossOffset(alignment, availableCross - crossSize, containerStyle.FlexWrap == "wrap-reverse");
        if (rightToLeft && column) crossOffset = availableCross - crossSize - crossOffset;
        return column
            ? new PositionedPoint(containerStyle.PaddingLeft + crossOffset, AuthoredPaddingTop(containerStyle) + mainOffset)
            : new PositionedPoint(containerStyle.PaddingLeft + mainOffset, AuthoredPaddingTop(containerStyle) + crossOffset);
    }

    private static double ResolveStaticCrossOffset(string alignment, double remaining, bool reverse) {
        if (alignment == "center") return remaining / 2D;
        if (alignment == "end") return remaining;
        if (alignment == "flex-end") return reverse ? 0D : remaining;
        if (alignment == "flex-start" || alignment == "stretch") return reverse ? remaining : 0D;
        return 0D;
    }

    private PositionedPoint ResolveGridStaticPoint(
        HtmlRenderBoxStyle style,
        HtmlRenderFlowBlock block,
        double containingWidth,
        double containingHeight,
        HtmlRenderBoxStyle containerStyle,
        bool positionedGridArea = false,
        bool rightToLeft = false) {
        double originX = positionedGridArea ? 0D : containerStyle.PaddingLeft;
        double originY = positionedGridArea ? 0D : AuthoredPaddingTop(containerStyle);
        double contentWidth = positionedGridArea
            ? containingWidth
            : Math.Max(0D, containingWidth - containerStyle.PaddingLeft - containerStyle.PaddingRight);
        double contentHeight = positionedGridArea
            ? containingHeight
            : Math.Max(0D, containingHeight - AuthoredPaddingTop(containerStyle) - containerStyle.PaddingBottom);
        string horizontal = ResolveGridAlignment(style.JustifySelf, containerStyle.JustifyItems);
        string vertical = ResolveGridAlignment(style.AlignSelf, containerStyle.AlignItems);
        double x = ResolveStaticBoxAlignment(horizontal, Math.Max(0D, contentWidth - block.Width));
        if (rightToLeft) x = contentWidth - block.Width - x;
        double y = ResolveStaticBoxAlignment(vertical, Math.Max(0D, contentHeight - block.Height));
        return new PositionedPoint(originX + x, originY + y);
    }

    private static double ResolveStaticBoxAlignment(string alignment, double remaining) {
        if (alignment == "center") return remaining / 2D;
        if (alignment == "end" || alignment == "flex-end") return remaining;
        return 0D;
    }

    private bool TryResolveContentOrigin(IElement element, IElement containingBlock, out PositionedPoint origin, bool fixedToViewport = false) {
        if (ReferenceEquals(element, containingBlock)) {
            if (IsRootLayoutContainer(element) && (fixedToViewport || !_registeredAbsoluteElements.Contains(element))
                && (!_layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? rootStyle)
                    || rootStyle.Position == "static" && !EstablishesTransformedContainingBlock(rootStyle) || fixedToViewport)) {
                origin = rootStyle != null && RequiresRootBox(element, rootStyle)
                    ? new PositionedPoint(rootStyle.MarginLeft + rootStyle.BorderLeftWidth + rootStyle.PaddingLeft,
                        rootStyle.MarginTop + rootStyle.BorderTopWidth + rootStyle.PaddingTop)
                    : PositionedPoint.Zero;
                return true;
            }
            if (_layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? containingStyle)) {
                origin = new PositionedPoint(containingStyle.PaddingLeft, AuthoredPaddingTop(containingStyle));
                return true;
            }
            origin = PositionedPoint.Zero;
            return false;
        }

        if (!_normalFlowPlacements.TryGetValue(element, out NormalFlowPlacement? placement)
            || !TryResolveContentOrigin(placement.Parent, containingBlock, out PositionedPoint parentOrigin, fixedToViewport)) {
            origin = PositionedPoint.Zero;
            return false;
        }

        origin = new PositionedPoint(
            parentOrigin.X + placement.X + placement.Style.MarginLeft + placement.Style.BorderLeftWidth + placement.Style.PaddingLeft,
            parentOrigin.Y + placement.Y + placement.Style.MarginTop + placement.Style.BorderTopWidth + placement.Style.PaddingTop);
        return true;
    }

    private sealed class NormalFlowPlacement {
        internal NormalFlowPlacement(IElement parent, double x, double y, HtmlRenderBoxStyle style) {
            Parent = parent;
            X = x;
            Y = y;
            Style = style;
        }
        internal IElement Parent { get; }
        internal double X { get; }
        internal double Y { get; }
        internal HtmlRenderBoxStyle Style { get; }
    }

    private sealed class PositionedContainingRect {
        internal PositionedContainingRect(double x, double y, double width, double height) {
            X = x;
            Y = y;
            Width = Math.Max(0.01D, width);
            Height = Math.Max(0.01D, height);
        }
        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
    }

    private sealed class PositionedStaticAnchor {
        internal PositionedStaticAnchor(IElement parent, double x, double y) {
            Parent = parent;
            X = x;
            Y = y;
        }
        internal IElement Parent { get; }
        internal double X { get; }
        internal double Y { get; }
    }

    private readonly struct PositionedPoint {
        internal PositionedPoint(double x, double y) {
            X = x;
            Y = y;
        }
        internal static PositionedPoint Zero => new PositionedPoint(0D, 0D);
        internal double X { get; }
        internal double Y { get; }
    }
}

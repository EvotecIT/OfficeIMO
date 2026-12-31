using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private IReadOnlyList<HtmlRenderVisual> SliceBlockVisuals(HtmlRenderFlowBlock block, double start, double end, PagedBackgroundWindow? backgroundWindow = null) {
        return SliceVisuals(SliceCandidates(block, start, end), start, end, includeEndAnchor: end >= block.PagedPaintExtent - 0.0001D,
            backgroundWindow: backgroundWindow);
    }

    private IReadOnlyList<HtmlRenderVisual> SliceVisuals(IEnumerable<HtmlRenderVisual> sourceVisuals, double start, double end, bool includeEndAnchor = false, PagedBackgroundWindow? backgroundWindow = null,
        HtmlRenderVisual? owner = null) {
        var fragment = new List<HtmlRenderVisual>();
        foreach (HtmlRenderVisual visual in SliceCandidates(sourceVisuals, owner, start, end)) {
            if (_slicesOnlyAnchors && !ContainsFlowAnchor(visual)) continue;
            int firstFragment = fragment.Count;
            try {
                double visualTop = SliceTop(visual);
                if (visual.BoxDecoration is { } decoration) {
                    if (_boxDivision is not { } division) {
                        // Other slices keep the paint of the whole box.
                        if (visual is HtmlRenderLayoutBox) continue;
                    } else if (visual is HtmlRenderLayoutBox box) {
                        double boxBottom = visualTop + visual.LayoutHeight;
                        if (Math.Min(end, boxBottom) <= Math.Max(start, visualTop) + 0.0001D) continue;
                        if (visualTop >= start - 0.0001D && boxBottom <= end + 0.0001D) fragment.Add(visual.Translate(0D, -start, fragment.Count));
                        else DivideBoxDecoration(box, division, fragment);
                        continue;
                    } else if (division.Divided.Contains(decoration)) continue;
                }
                if (visual is HtmlRenderLogicalTextGroup { IsFlowAnchor: true }) {
                    // Interior points belong to the following fragment; the
                    // terminal point belongs to the final fragment exactly once.
                    if (visualTop >= start - 0.0001D
                        && (visualTop < end - 0.0001D || includeEndAnchor && visualTop <= end + 0.0001D)) {
                        fragment.Add(visual.Translate(0D, -start, fragment.Count));
                    }
                    continue;
                }
                if (visual is HtmlRenderBorderLines borderLines) {
                    SliceBorderLines(borderLines, start, end, fragment);
                    continue;
                }
                bool containsFlowAnchor = (_pageFloatEntries.Count > 0 || _columnEdgeFloatEntries.Count > 0 || _positionedAnchors.Count > 0) && ContainsFlowAnchor(visual);
                double visualBottom = SliceBottom(visual);
                if (visual is HtmlRenderShape { CollapsedBorderBoundaryY: double boundary }
                    && Math.Abs(boundary - start) <= 0.0001D) {
                    // A resumed fragment retains both sides of its starting rule.
                    // The preceding fragment clips that rule at its ending centerline.
                    fragment.Add(_slicesColumn ? ResumeColumnRule(visual, start, fragment.Count) : visual.Translate(0D, -start, fragment.Count));
                    continue;
                }

                double intersectionTop = Math.Max(start, visualTop);
                double intersectionBottom = Math.Min(end, visualBottom);
                if (intersectionBottom <= intersectionTop + 0.0001D && !containsFlowAnchor) continue;

                if (_options.Mode == HtmlRenderMode.Paged
                    && visual is HtmlRenderShape { CanExtendFragmentColumnRule: true, LinkUri: null } rule
                    && backgroundWindow is { } ruleWindow
                    && Math.Abs(visualBottom - end) <= 0.0001D
                    && ruleWindow.End > end + 0.0001D) {
                    // A page break before the next spanner ends this column set, while its
                    // rule reaches the physical page edge. Keep the source cut
                    // so the extended paint cannot recur beside the next spanner.
                    HtmlRenderShape extended = ExtendFragmentColumnRule(rule, ruleWindow.End);
                    fragment.Add(CreateVerticallyClippedVisualFragment(extended, start,
                        intersectionTop, ruleWindow.End, fragment.Count));
                    continue;
                }

                if (visual is HtmlRenderShape { CanExtendFragmentBackground: true, LinkUri: null } background
                    && backgroundWindow is { } window) {
                    double paintBottom = visualBottom > end + 0.0001D
                        ? Math.Max(intersectionBottom, window.ResolveEnd(visualBottom)) : intersectionBottom;
                    if (paintBottom > intersectionBottom + 0.0001D) {
                        // Only ancestor backdrop paint spans footer reservations and safe-cut slack.
                        // Source content and the CSS flow retain the original slice window.
                        OfficeShape fill = OfficeShape.Rectangle(background.Width,
                            Math.Max(background.Height, paintBottom - background.Y));
                        fill.FillColor = background.InnerShape.FillColor;
                        fill.StrokeWidth = 0D;
                        HtmlRenderShape extended = background.CopyStackingContextTo(new HtmlRenderShape(fill,
                            background.X, background.Y, background.PaintOrder, source: background.Source,
                            layoutY: background.LayoutY, layoutHeight: background.LayoutHeight));
                        fragment.Add(CreateVerticallyClippedVisualFragment(extended, start,
                            intersectionTop, paintBottom, fragment.Count));
                        AppendFragmentSideBorders(fragment, background, start, intersectionBottom, paintBottom);
                        continue;
                    }
                }

                bool fullyContained = visualTop >= start - 0.0001D && visualBottom <= end + 0.0001D;
                if (fullyContained && !containsFlowAnchor) {
                    fragment.Add(visual.Translate(0D, -start, fragment.Count));
                    continue;
                }

                if (visual is HtmlRenderClipGroup clipGroup) {
                    IReadOnlyList<HtmlRenderVisual> children = SliceVisuals(clipGroup.Visuals, start, end, includeEndAnchor, backgroundWindow, clipGroup);
                    if (children.Count > 0) {
                        fragment.Add(new HtmlRenderClipGroup(
                            clipGroup.ClipX,
                            clipGroup.ClipY - start,
                            clipGroup.ClipWidth,
                            clipGroup.ClipHeight,
                            clipGroup.ClipHorizontal,
                            clipGroup.ClipVertical,
                            children,
                            fragment.Count,
                            clipGroup.Source,
                            Math.Max(start, clipGroup.LayoutY) - start,
                            clipGroup.IsViewportOverflow, clipGroup.IsFlowFragment, clipGroup.LegacyClipOwnerNodeId));
                    }
                    continue;
                }

                if (visual is HtmlRenderSemanticGroup semanticGroup) {
                    IReadOnlyList<HtmlRenderVisual> children = SliceVisuals(semanticGroup.Visuals, start, end, includeEndAnchor, backgroundWindow, semanticGroup);
                    if (children.Count > 0) {
                        fragment.Add(new HtmlRenderSemanticGroup(
                            semanticGroup.Role,
                            semanticGroup.X,
                            semanticGroup.Y - start,
                            semanticGroup.Width,
                            Math.Max(0.01D, intersectionBottom - intersectionTop),
                            children,
                            fragment.Count,
                            semanticGroup.Source,
                            semanticGroup.ColumnSpan,
                            semanticGroup.RowSpan,
                            semanticGroup.HeaderScope,
                            semanticGroup.LayoutY - start,
                            semanticGroup.StructureElementKey, altText: semanticGroup.AltText, mathMlSource: semanticGroup.MathMlSource, logicalOrder: semanticGroup.LogicalOrder, listStyleType: semanticGroup.ListStyleType,
                            tableRowGroup: semanticGroup.TableRowGroup));
                    }
                    if (_boxDivision != null && IsTableFormattingGroup(semanticGroup)) _boxDivision.PlaceRepeatedGroups(semanticGroup, fragment);
                    continue;
                }

                if (visual is HtmlRenderLayoutRegion layoutRegion) {
                    IReadOnlyList<HtmlRenderVisual> children = SliceVisuals(layoutRegion.Visuals, start, end, includeEndAnchor, backgroundWindow, layoutRegion);
                    fragment.Add(new HtmlRenderLayoutRegion(
                        layoutRegion.SourceKey,
                        layoutRegion.RegionKind,
                        layoutRegion.SourceText,
                        layoutRegion.Position,
                        layoutRegion.FloatSide,
                        layoutRegion.ZIndex,
                        layoutRegion.BackgroundLayerCount,
                        layoutRegion.BoxShadowLayerCount,
                        layoutRegion.BackgroundColor,
                        layoutRegion.X,
                        layoutRegion.Y - start,
                        layoutRegion.Width,
                        Math.Max(0.01D, intersectionBottom - intersectionTop),
                        children,
                        fragment.Count,
                        layoutRegion.Source,
                        layoutRegion.LayoutY - start));
                    continue;
                }

                if (visual is HtmlRenderBookmarkAnchor bookmarkAnchor) {
                    if (bookmarkAnchor.LayoutY >= start - 0.0001D && bookmarkAnchor.LayoutY < end - 0.0001D) {
                        fragment.Add(new HtmlRenderBookmarkAnchor(
                            bookmarkAnchor.SemanticNodeId,
                            bookmarkAnchor.Text,
                            bookmarkAnchor.X,
                            bookmarkAnchor.Y - start,
                            bookmarkAnchor.Width,
                            bookmarkAnchor.Height,
                            fragment.Count,
                            bookmarkAnchor.Source,
                            bookmarkAnchor.LayoutY - start));
                    }
                    continue;
                }

                if (visual is HtmlRenderLogicalTextGroup logicalTextGroup) {
                    IReadOnlyList<HtmlRenderVisual> children = SliceVisuals(logicalTextGroup.Visuals, start, end, includeEndAnchor, backgroundWindow, logicalTextGroup);
                    if (children.Count > 0) {
                        fragment.Add(new HtmlRenderLogicalTextGroup(
                            ResolveLogicalText(children, logicalTextGroup.Text),
                            logicalTextGroup.X,
                            logicalTextGroup.Y - start,
                            logicalTextGroup.Width,
                            Math.Max(0.01D, intersectionBottom - intersectionTop),
                            children,
                            fragment.Count,
                            logicalTextGroup.Source,
                            logicalTextGroup.LayoutY - start,
                            logicalScope: logicalTextGroup.LogicalScope) { SemanticSourceOrder = logicalTextGroup.SemanticSourceOrder });
                    }
                    continue;
                }

                if (visual is HtmlRenderEffectGroup effectGroup) {
                    // Relative positioning moves the box and its paint, while pages are cut in the normal flow.
                    double relativeOffset = effectGroup.RelativePaintOffsetY;
                    HtmlRenderTransformedBox? transformedBox = effectGroup.TransformedBox?.Slice(
                        start + relativeOffset, Math.Min(end, visualBottom) + relativeOffset);
                    bool dividesBeforeMoving = transformedBox?.DividesBeforeMoving == true;
                    bool translated = TryGetVerticalPaintTranslation(effectGroup.Transform, out double verticalTranslation) && !dividesBeforeMoving;
                    if (!translated) verticalTranslation = 0D;
                    double childStart = translated ? start - verticalTranslation : start;
                    double childEnd = translated ? end - verticalTranslation : end;
                    // No other page can show what a moved box had before its first or after its last part.
                    if (verticalTranslation < 0D && start <= visualTop + 0.0001D) childStart = start;
                    if (verticalTranslation > 0D && includeEndAnchor) childEnd = Math.Max(childEnd, visualBottom);
                    BoxDivision? division = _boxDivision;
                    bool fillsPage = childStart == start && childEnd == end && (division != null || effectGroup.Transform.Equals(OfficeTransform.Identity));
                    // A moved box is divided where the move has put it, so its parts have no edges of their own.
                    if (childStart != start || childEnd != end) _boxDivision = null;
                    IReadOnlyList<HtmlRenderVisual> children;
                    double above, below;
                    try {
                        children = SliceDividedVisuals(effectGroup.Visuals, childStart, childEnd, includeEndAnchor,
                            fillsPage ? backgroundWindow : null, effectGroup, out above, out below);
                        if (fillsPage) below = Math.Max(below, BackgroundSlack(visualBottom));
                    } finally {
                        _boxDivision = division;
                    }
                    if (children.Count > 0) {
                        if (Math.Abs(childStart - start) > 0.0001D) {
                            // Child fragments are rebased to their pre-transform window;
                            // move them back to this page before applying the effect.
                            children = children.Select((child, index) =>
                                child.Translate(0D, childStart - start, index)).ToList();
                        }
                        double translatedY = -start;
                        HtmlRenderGroupEffects? effects = effectGroup.Effects?.Translate(0D, -start);
                        OfficeTransform transform = OfficeTransform.Translate(0D, -translatedY)
                            .Then(effectGroup.Transform)
                            .Then(OfficeTransform.Translate(0D, translatedY));
                        if (transformedBox != null) {
                            _dividesTransformedBox |= !dividesBeforeMoving;
                            transformedBox = transformedBox.Translate(0D, -start).Extend(above, below);
                            (transform, HtmlRenderGroup3D? plane) = transformedBox.Resolve(transformedBox.X, transformedBox.Y, transformedBox.Height);
                            // The children were chosen for the move of the whole box, which a percentage makes differ from that of its part.
                            if (translated) {
                                double correction = verticalTranslation - transform.OffsetY;
                                transform = transform.Then(OfficeTransform.Translate(0D, correction));
                                if (plane?.Transform is { } spatial) plane = plane with { Transform = HtmlMatrix3D.Translate(0D, correction, 0D).Multiply(spatial) };
                            }
                            // The parts share the identity that their children use to find the plane.
                            if (plane != null && effects?.ThreeD is { } whole)
                                effects = effects with { ThreeD = whole with { Transform = plane.Transform, Perspective = plane.Perspective } };
                        }
                        fragment.Add(new HtmlRenderEffectGroup(
                            effectGroup.X,
                            (transformedBox == null ? effectGroup.Y - start : intersectionTop - start + relativeOffset) - above,
                            effectGroup.Width,
                            Math.Max(0.01D, intersectionBottom - intersectionTop + above + below),
                            transform,
                            effectGroup.Opacity,
                            children,
                            fragment.Count,
                            effectGroup.Source,
                            Math.Max(start, effectGroup.LayoutY) - start - above,
                            effects).WithTransformedBox(transformedBox));
                    }
                    continue;
                }

                if (visual is HtmlRenderLayoutBox layoutBox) {
                    fragment.Add(new HtmlRenderLayoutBox(layoutBox.X,
                        layoutBox.Y + intersectionTop - layoutBox.LayoutY - start,
                        layoutBox.Width, Math.Max(0.01D, intersectionBottom - intersectionTop),
                        fragment.Count, layoutBox.Source, intersectionTop - start,
                        layoutBox.IsAbsolutePrintOverflow));
                    continue;
                }

                if (visual is HtmlRenderPathClipGroup pathClip) {
                    // Keep one source occurrence of text and flow anchors while
                    // retaining the authored path in its original coordinates.
                    IReadOnlyList<HtmlRenderVisual> children = SliceDividedVisuals(pathClip.Visuals, start, end, includeEndAnchor,
                        backgroundWindow, pathClip, out double above, out double below);
                    below = Math.Max(below, BackgroundSlack(visualBottom));
                    if (children.Count > 0 && _boxDivision is { } division && pathClip.ClonedPath is { } cloned) {
                        (double partTop, double partBottom) = division.PartOf(cloned.X, cloned.Y, cloned.X + cloned.Width, cloned.Y + cloned.Height);
                        if (cloned.Resolve(Math.Max(0.01D, partBottom - partTop)) is { } partPath) {
                            fragment.Add(new HtmlRenderPathClipGroup(cloned.X + partPath.X, partTop + partPath.Y + pathClip.Y - pathClip.LayoutY, partPath.ClipPath, children,
                                fragment.Count, pathClip.Source, partTop + partPath.Y) {
                                ClonedPath = division.RetainsParts ? cloned with { Y = partTop, Height = partBottom - partTop } : null
                            });
                            continue;
                        }
                    }
                    if (children.Count > 0) {
                        var slicedPath = new HtmlRenderPathClipGroup(pathClip.ClipX, pathClip.ClipY - start,
                            pathClip.ClipPath, children, 0, pathClip.Source, pathClip.LayoutY - start) { DividedPath = pathClip.DividedPath };
                        double clipY = intersectionTop - start - above;
                        fragment.Add(new HtmlRenderClipGroup(pathClip.X, clipY, pathClip.Width,
                            Math.Max(0.01D, intersectionBottom - intersectionTop + above + below),
                            clipHorizontal: false, clipVertical: true, new[] { slicedPath },
                            fragment.Count, pathClip.Source, clipY));
                    }
                    continue;
                }

                if (visual is HtmlRenderImage
                    || visual is HtmlRenderDrawing
                    || visual is HtmlRenderImagePattern
                    || visual is HtmlRenderShape
                    || visual is HtmlRenderAnchorFragment) {
                    fragment.Add(CreateVerticallyClippedVisualFragment(visual, start, intersectionTop, intersectionBottom, fragment.Count));
                    continue;
                }

                if (visual is HtmlRenderText) {
                    // A line that no page boundary can avoid, as in a moved box, stays whole on the page with its middle.
                    double middle = (visualTop + visualBottom) / 2D;
                    if (middle >= start && middle < end) fragment.Add(visual.Translate(0D, -start, fragment.Count));
                    continue;
                }

                _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.VisualFragmentUnsupported, "A visual crossing a forced page boundary could not be represented safely in the current fragment.", OfficeDiagnosticSeverity.Warning, visual.Source, visual.Kind.ToString());
            } finally {
                for (int index = firstFragment; index < fragment.Count; index++) {
                    HtmlRenderBoxDecoration? part = fragment[index].BoxDecoration;
                    visual.CopyStackingContextTo(fragment[index]);
                    if (visual.BoxDecoration != null) fragment[index].BoxDecoration = _boxDivision == null ? null
                        : visual is HtmlRenderLayoutBox ? part : visual.BoxDecoration;
                }
            }
        }

        return fragment;

        // Backgrounds of a box that continues on the next page also fill the space below the last line.
        double BackgroundSlack(double bottom) => backgroundWindow is { } window && bottom > end + 0.0001D
            ? Math.Max(0D, window.ResolveEnd(bottom) - end) : 0D;
    }

    /// <summary>Slices the children of a container and measures what its part paints above and below its source range.</summary>
    private IReadOnlyList<HtmlRenderVisual> SliceDividedVisuals(IReadOnlyList<HtmlRenderVisual> visuals, double start, double end,
        bool includeEndAnchor, PagedBackgroundWindow? backgroundWindow, HtmlRenderVisual owner, out double above, out double below) {
        BoxDivision? division = _boxDivision;
        double outerAbove = division?.Above ?? 0D, outerBelow = division?.Below ?? 0D;
        if (division != null) division.Above = division.Below = 0D;
        IReadOnlyList<HtmlRenderVisual> fragment = SliceVisuals(visuals, start, end, includeEndAnchor, backgroundWindow, owner);
        above = division?.Above ?? 0D;
        below = division?.Below ?? 0D;
        if (division != null) {
            division.Above = Math.Max(outerAbove, above);
            division.Below = Math.Max(outerBelow, below);
        }
        return fragment;
    }

    /// <summary>Slices the lines of a grid by the rules that <see cref="SliceVisuals"/> has for a single line.</summary>
    private void SliceBorderLines(HtmlRenderBorderLines lines, double start, double end, List<HtmlRenderVisual> fragment) {
        lines.Slice(start, end, line => {
            // A resumed fragment retains both sides of its starting rule.
            if (line.CollapsedBorderBoundaryY is double boundary && Math.Abs(boundary - start) <= 0.0001D)
                return _slicesColumn ? HtmlRenderLineFit.Cut : HtmlRenderLineFit.Whole;
            double bottom = line.LayoutY + line.LayoutHeight;
            if (Math.Min(end, bottom) <= Math.Max(start, line.LayoutY) + 0.0001D) return HtmlRenderLineFit.Outside;
            return line.LayoutY >= start - 0.0001D && bottom <= end + 0.0001D ? HtmlRenderLineFit.Whole : HtmlRenderLineFit.Cut;
        }, part => fragment.Add(part.Translate(0D, -start, fragment.Count)),
            line => fragment.Add(_slicesColumn && line.CollapsedBorderBoundaryY is double boundary && Math.Abs(boundary - start) <= 0.0001D
                ? ResumeColumnRule(line, start, fragment.Count)
                : CreateVerticallyClippedVisualFragment(line, start, Math.Max(start, line.LayoutY),
                    Math.Min(end, line.LayoutY + line.LayoutHeight), fragment.Count)));
    }

    /// <summary>
    /// Places the rule that starts a column. Half of it is painted above the column, which can be the end of the page
    /// before, so the rule belongs to the content below it.
    /// </summary>
    private static HtmlRenderVisual ResumeColumnRule(HtmlRenderVisual rule, double start, int paintOrder) {
        double above = Math.Max(0D, start - rule.LayoutY);
        return rule.Translate(0D, above - start, paintOrder).TranslatePaint(0D, -above, paintOrder);
    }

    private bool ContainsFlowAnchor(HtmlRenderVisual visual) {
        foreach (HtmlRenderVisual child in EnumeratePageFloatVisuals(new[] { visual })) {
            ChargeLayoutOperation("page-float fragment anchors");
            if (child is HtmlRenderLogicalTextGroup { IsFlowAnchor: true }) return true;
        }
        return false;
    }

    private static HtmlRenderClipGroup CreateVerticallyClippedVisualFragment(
        HtmlRenderVisual visual,
        double fragmentStart,
        double intersectionTop,
        double intersectionBottom,
        int paintOrder) {
        double clipY = intersectionTop - fragmentStart;
        return new HtmlRenderClipGroup(
            visual.X,
            clipY,
            visual.Width,
            Math.Max(0.01D, intersectionBottom - intersectionTop),
            clipHorizontal: false,
            clipVertical: true,
            new[] { visual.Translate(0D, -fragmentStart, 0) },
            paintOrder,
            visual.Source,
            clipY, isFlowFragment: true);
    }

}

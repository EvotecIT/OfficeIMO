using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private double ResolveFlexBasis(FlexItem item, double availableWidth, int intrinsicDepth = 0, IReadOnlyList<IntrinsicTextRun>? resolvedRuns = null) {
        HtmlRenderBoxStyle style = item.Style;
        double boxBasis;
        if (style.FlexBasis != "auto") {
            if (TryResolveLength(style.FlexBasis, availableWidth, style, out double parsed)) {
                boxBasis = Math.Max(0D, parsed) + (style.BorderBox ? 0D : ResolveFlexItemInsetStyle(item, style).HorizontalInsets);
            } else if (IsContentFlexBasis(style.FlexBasis)) {
                // The keywords size the item as the width would, whatever width it has.
                item.Style = ResolveFlexBasisStyle(style, availableWidth);
                try {
                    boxBasis = ResolveFlexAutoBoxBasis(item, availableWidth, intrinsicDepth);
                } finally {
                    item.Style = style;
                }
            } else {
                ReportUnsupportedFlexValue(item, "flex-basis=" + style.FlexBasis);
                boxBasis = ResolveFlexAutoBoxBasis(item, availableWidth, intrinsicDepth, resolvedRuns);
            }
        } else {
            boxBasis = ResolveFlexAutoBoxBasis(item, availableWidth, intrinsicDepth, resolvedRuns);
        }

        return Math.Max(0D, boxBasis + style.MarginLeft + style.MarginRight);
    }

    private static bool IsContentFlexBasis(string basis) =>
        basis is "content" or "min-content" or "max-content" or "fit-content" or "stretch" or "-webkit-fill-available";

    private static HtmlRenderBoxStyle ResolveFlexBasisStyle(HtmlRenderBoxStyle style, double availableWidth) {
        // The limits of the item apply when its line shares the space, and not to the basis.
        HtmlRenderBoxStyle basis = WithoutWidthConstraints(style);
        basis.FlexBasis = "auto";
        basis.IntrinsicWidth = style.FlexBasis switch {
            "min-content" => new(HtmlRenderIntrinsicWidthKind.MinContent),
            "max-content" => new(HtmlRenderIntrinsicWidthKind.MaxContent),
            "fit-content" => new(HtmlRenderIntrinsicWidthKind.FitContent),
            _ => null
        };
        // The widths of the item itself may be known already.
        basis.IntrinsicWidthsResolved = false;
        if (style.FlexBasis is "stretch" or "-webkit-fill-available")
            SetPositionedExplicitWidth(basis, availableWidth);
        return basis;
    }

    private double ResolveFlexAutoBoxBasis(FlexItem item, double availableWidth, int intrinsicDepth, IReadOnlyList<IntrinsicTextRun>? resolvedRuns = null) =>
        resolvedRuns != null
            ? ResolveFlexAutoBoxBasisCore(item, availableWidth, intrinsicDepth, resolvedRuns)
            : ResolveNestedWidths(NestedMeasurementKind.FlexAutoBasis, item.Element, availableWidth, item.Style, intrinsicDepth, 0,
                (Engine: this, item, availableWidth, intrinsicDepth),
                static call => (0D, call.Engine.ResolveFlexAutoBoxBasisCore(call.item, call.availableWidth, call.intrinsicDepth, null))).Maximum;

    private double ResolveFlexAutoBoxBasisCore(FlexItem item, double availableWidth, int intrinsicDepth, IReadOnlyList<IntrinsicTextRun>? resolvedRuns) {
        HtmlRenderBoxStyle style = item.Style;
        string tag = item.TagName;
        if (IsReplacedImageElementTag(tag) && item.Element != null) return ResolveReplacedImageBoxWidth(item.Element, style);
        if (IsFormControlElement(tag) && item.Element != null && !UsesButtonChildLayout(item.Element)) {
            double outerWidth = intrinsicDepth > 0
                ? ResolveFormControlIntrinsicOuterWidth(item.Element, style, availableWidth)
                : ResolveFormControlOuterWidth(item.Element, style, availableWidth);
            return Math.Max(0D, outerWidth - style.MarginLeft - style.MarginRight);
        }
        if (item.Element != null && HasUnresolvedIntrinsicWidths(style)) {
            return Math.Max(0D, ResolveGridContentContributions(item, availableWidth, intrinsicDepth + 1, includeDescendantInsets: true).Maximum
                - style.MarginLeft - style.MarginRight);
        }
        if (HasUnresolvedIntrinsicWidths(style)) {
            IReadOnlyList<IntrinsicTextRun> text = ResolveInFlowIntrinsicTextRuns(item, availableWidth, includeDescendantInsets: true);
            style = ApplyIntrinsicWidthValues(style, MeasureMinContentRuns(text), MeasureMaxContentRuns(text), availableWidth);
        }
        if (style.ExplicitWidth.HasValue) {
            return style.ExplicitWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets);
        }

        if (item.Element != null && UsesTableIntrinsicSizing(item.Element, style)) {
            // The table's source columns and caption determine its auto basis;
            // flex allocation can then grow or shrink that border box normally.
            double outerWidth = ResolveIntrinsicTableOuterWidths(item.Element, style, availableWidth, intrinsicDepth + 1).Maximum;
            return Math.Max(0D, outerWidth - style.MarginLeft - style.MarginRight);
        }
        if (item.Element != null
            && style.Display == "flex"
            && (style.FlexDirection == "row" || style.FlexDirection == "row-reverse")) {
            EnsureDepth(intrinsicDepth + 1, item.Element);
            if (TryCollectFlexItems(item.Element, availableWidth, style, intrinsicDepth + 1,
                    captureRunningElements: false, out List<FlexItem> nestedItems, out _, registerOutOfFlowElements: false)) {
                double nestedWidth = nestedItems.Sum(child => ResolveFlexIntrinsicItemWidth(child, availableWidth, intrinsicDepth + 1))
                    + style.ColumnGap * Math.Max(0, nestedItems.Count - 1);
                nestedWidth = IncludeLegendWidth(item.Element, style, availableWidth, intrinsicDepth + 1, 0D, nestedWidth).Maximum;
                return Math.Min(availableWidth, nestedWidth + style.HorizontalInsets);
            }
        }
        IReadOnlyList<IntrinsicTextRun> runs = resolvedRuns ?? ResolveInFlowIntrinsicTextRuns(item, availableWidth, includeDescendantInsets: true);
        double measured = runs.Count == 0 ? 0D : MeasureMaxContentRuns(runs);
        if (item.Element != null) {
            foreach (IElement child in item.Element.Children) {
                if (IsClosedDisclosureChild(child)) continue;
                HtmlRenderBoxStyle childStyle = _styleResolver.Resolve(child, availableWidth, style);
                if (childStyle.Display == "none" || childStyle.Position == "absolute" || childStyle.Position == "fixed"
                    || !HtmlRenderStyleResolver.IsBlockElement(child, childStyle)) continue;
                if (childStyle.Display == "flex" && childStyle.FlexDirection is "row" or "row-reverse") {
                    HtmlRenderBoxStyle intrinsicStyle = childStyle;
                    if (intrinsicStyle.ExplicitWidthUsesPercentage) {
                        intrinsicStyle = intrinsicStyle.Clone();
                        intrinsicStyle.ExplicitWidth = null;
                        intrinsicStyle.ExplicitWidthUsesPercentage = false;
                    }
                    measured = Math.Max(measured,
                        ResolveFlexAutoBoxBasis(new FlexItem(child, intrinsicStyle, 0), availableWidth, intrinsicDepth + 1)
                        + intrinsicStyle.MarginLeft + intrinsicStyle.MarginRight);
                    continue;
                }
            }
        }
        return measured + style.HorizontalInsets;
    }

    private double ResolveFlexIntrinsicItemWidth(FlexItem item, double availableWidth, int intrinsicDepth) {
        NormalizeFlexIntrinsicConstraints(item);
        item.AutomaticMinimumMainSize = ResolveFlexAutomaticMinimumWidth(item, availableWidth);
        return ResolveFlexMaxContentContribution(item, availableWidth, intrinsicDepth, null);
    }

    /// <summary>A flex basis is limited by the content-based widths of its item, which therefore have to be known.</summary>
    private void ResolveFlexBasisItemWidths(FlexItem item, double availableWidth, int intrinsicDepth) {
        if (item.Element == null || item.Style.FlexBasis == "auto" || !HasUnresolvedIntrinsicWidths(item.Style)) return;
        item.Style = ResolveIntrinsicWidths(item.Element, WithoutCyclicIntrinsicLimits(item.Style), availableWidth, intrinsicDepth + 1);
    }

    /// <summary>The width of an item in a container as wide as its content. The flex basis limits only an item that may not grow or shrink.</summary>
    private double ResolveFlexMaxContentContribution(FlexItem item, double availableWidth, int intrinsicDepth, IReadOnlyList<IntrinsicTextRun>? resolvedRuns) {
        ResolveFlexBasisItemWidths(item, availableWidth, intrinsicDepth);
        double basis = ResolveFlexBasis(item, availableWidth, intrinsicDepth, resolvedRuns);
        if (item.Style.FlexBasis == "auto") return ClampFlexMainSize(item, basis, vertical: false);
        double content = ResolveFlexAutoBoxBasis(item, availableWidth, intrinsicDepth, resolvedRuns) + item.Style.MarginLeft + item.Style.MarginRight;
        if (item.Style.FlexGrow <= 0D) content = Math.Min(content, basis);
        if (item.Style.FlexShrink <= 0D) content = Math.Max(content, basis);
        return ClampFlexMainSize(item, content, vertical: false);
    }

    private static void NormalizeFlexIntrinsicConstraints(FlexItem item) {
        HtmlRenderBoxStyle style = item.Style;
        if (style.ExplicitWidthUsesPercentage || style.MaxWidthUsesPercentage
            || style.MinWidthWithIndefiniteReference.HasValue) {
            // Cyclic percentages cannot size their own indefinite flex parent.
            // Keep the absolute contribution of a minimum and definite maxima.
            item.Style = style.Clone();
            if (style.ExplicitWidthUsesPercentage) {
                item.Style.ExplicitWidth = null;
                item.Style.ExplicitWidthUsesPercentage = false;
            }
            if (style.MaxWidthUsesPercentage) {
                item.Style.MaxWidth = null;
                item.Style.MaxWidthUsesPercentage = false;
            }
            if (style.MinWidthWithIndefiniteReference.HasValue) {
                item.Style.MinWidth = style.MinWidthWithIndefiniteReference;
            }
        }
    }

    private double ResolveFlexAutomaticMinimumWidth(FlexItem item, double availableWidth) =>
        ResolveNestedWidths(NestedMeasurementKind.FlexAutomaticMinimum, item.Element, availableWidth, item.Style, 0, 0,
            (Engine: this, item, availableWidth),
            static call => (call.Engine.ResolveFlexAutomaticMinimumWidthCore(call.item, call.availableWidth), 0D)).Minimum;

    private double ResolveFlexAutomaticMinimumWidthCore(FlexItem item, double availableWidth) {
        HtmlRenderBoxStyle style = item.Style;
        if (style.MinWidth.HasValue || style.OverflowX is not ("visible" or "clip")) return 0D;

        double minimum;
        if (IsReplacedImageElementTag(item.TagName) && item.Element != null) {
            // The width that the height and ratio ask for; an authored width caps it below.
            HtmlRenderBoxStyle contentStyle = style.Clone();
            contentStyle.ExplicitWidth = null;
            contentStyle.ExplicitWidthUsesPercentage = false;
            minimum = ResolveReplacedImageBoxWidth(item.Element, contentStyle, validateSurface: false);
        } else if (item.Element != null && UsesTableIntrinsicSizing(item.Element, style)) {
            // Measure the content suggestion independently of an authored width.
            // The ordinary specified-size cap below still permits a narrow table
            // to shrink, while each source column contributes its own minimum.
            HtmlRenderBoxStyle contentStyle = style.Clone();
            contentStyle.ExplicitWidth = null;
            contentStyle.ExplicitWidthUsesPercentage = false;
            double outerMinimum = ResolveIntrinsicTableOuterWidths(item.Element, contentStyle, availableWidth, 1).Minimum;
            minimum = Math.Max(0D, outerMinimum - contentStyle.MarginLeft - contentStyle.MarginRight);
        } else {
            IReadOnlyList<IntrinsicTextRun> runs = ResolveInFlowIntrinsicTextRuns(item, availableWidth);
            double content = runs.Count == 0 ? 0D : MeasureMinContentRuns(runs);
            content = Math.Max(content, ResolveDescendantReplacedGridContribution(item, availableWidth, minimum: true));
            content = Math.Max(content, ResolveDescendantDefiniteFlexWidth(item, availableWidth));
            minimum = content + style.HorizontalInsets;
        }
        if (style.ExplicitWidth.HasValue)
            minimum = Math.Min(minimum, style.ExplicitWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        if (style.MaxWidth.HasValue)
            minimum = Math.Min(minimum, style.MaxWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        return Math.Max(0D, minimum + style.MarginLeft + style.MarginRight);
    }

    private double ResolveDescendantDefiniteFlexWidth(FlexItem item, double availableWidth) =>
        item.Element == null ? 0D : ResolveDescendantDefiniteFlexWidth(item.Element, item.Style, availableWidth, 1);

    private double ResolveDescendantDefiniteFlexWidth(IElement parent, HtmlRenderBoxStyle parentStyle, double availableWidth, int depth) {
        double maximum = 0D;
        foreach (IElement child in parent.Children) {
            EnsureDepth(depth, child);
            if (IsClosedDisclosureChild(child) || ShouldSkipElement(child)) continue;
            HtmlRenderBoxStyle childStyle = _styleResolver.Resolve(child, availableWidth, parentStyle);
            if (childStyle.Display == "none" || childStyle.Position == "absolute" || childStyle.Position == "fixed") continue;
            if (IsReplacedImageElement(child)) continue;

            double contribution;
            if (childStyle.ExplicitWidth.HasValue && !childStyle.ExplicitWidthUsesPercentage && childStyle.Display != "inline") {
                contribution = ResolveBoxWidth(availableWidth, childStyle) + childStyle.MarginLeft + childStyle.MarginRight;
            } else {
                double descendant = ResolveDescendantDefiniteFlexWidth(child, childStyle, availableWidth, depth + 1);
                contribution = descendant > 0D ? ResolveGridMeasuredContribution(childStyle, descendant) : 0D;
            }
            maximum = Math.Max(maximum, contribution);
        }
        return maximum;
    }

    private static string CollapseFlexText(string value) {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;
        return string.Join(" ", value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    }

}

using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Includes authored box edges and constraints without interpreting the source element as replaced content.</summary>
    private static bool TryResolveDefiniteIntrinsicBoxContribution(HtmlRenderBoxStyle style, out double contribution) {
        contribution = 0D;
        if (!style.ExplicitWidth.HasValue || style.ExplicitWidthUsesPercentage) return false;
        double boxWidth = style.ExplicitWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets);
        if (style.MaxWidth.HasValue) boxWidth = Math.Min(boxWidth, style.MaxWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        if (style.MinWidth.HasValue) boxWidth = Math.Max(boxWidth, style.MinWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        contribution = Math.Max(1D, boxWidth + style.MarginLeft + style.MarginRight);
        return true;
    }

    /// <summary>Resolves content-based widths once the available width is known, before margins and numeric layout.</summary>
    /// <remarks>Images resolve theirs from their own size and ratio.</remarks>
    private HtmlRenderBoxStyle ResolveIntrinsicWidths(IElement element, HtmlRenderBoxStyle style, double availableWidth, int depth) {
        if (!style.HasIntrinsicWidths || style.IntrinsicWidthsResolved || IsReplacedImageElement(element)
            || IsInternalTableDisplay(style.Display)) return style;
        // Controls have borders and padding of their own, which belong to the content-based width of a border box.
        if (IsFormControlElement(element.LocalName)) style = CreateFormControlStyle(element, style);
        HtmlRenderBoxStyle content = WithoutWidthConstraints(style);
        (double minimum, double maximum) = ResolveNestedWidths(NestedMeasurementKind.ContentWidths, element, availableWidth, content, depth, 0,
            (Engine: this, element, content, availableWidth, depth),
            static call => call.Engine.MeasureContentWidths(call.element, call.content, call.availableWidth, call.depth));
        return ApplyIntrinsicWidthValues(style, minimum, maximum, availableWidth);
    }

    private static bool HasUnresolvedIntrinsicWidths(HtmlRenderBoxStyle style) => style.HasIntrinsicWidths && !style.IntrinsicWidthsResolved;

    private static HtmlRenderBoxStyle WithoutWidthConstraints(HtmlRenderBoxStyle style) {
        style = style.Clone();
        style.IntrinsicWidth = style.IntrinsicMinWidth = style.IntrinsicMaxWidth = null;
        style.ExplicitWidth = style.MinWidth = style.MinWidthWithIndefiniteReference = style.MaxWidth = null;
        style.ExplicitWidthUsesPercentage = style.MaxWidthUsesPercentage = false;
        return style;
    }

    private (double Minimum, double Maximum) MeasureContentWidths(IElement element, HtmlRenderBoxStyle style, double availableWidth, int depth) {
        double outside = style.HorizontalInsets + style.MarginLeft + style.MarginRight;
        if (UsesTableIntrinsicSizing(element, style)) {
            (double least, double most) = ResolveIntrinsicTableOuterWidths(element, style, availableWidth, depth);
            return (Math.Max(0D, least - outside), Math.Max(0D, most - outside));
        }
        if (IsFormControlElement(element.LocalName) && !UsesButtonChildLayout(element)) {
            double content = ResolveDefaultFormControlContentWidth(element, style, availableWidth);
            if (element.LocalName != "button") return (content, content);
            IReadOnlyList<IntrinsicTextRun> label = ResolveInFlowIntrinsicTextRuns(new FlexItem(element, style, 0), availableWidth, depth);
            return (label.Count == 0 ? content : Math.Min(content, MeasureMinContentRuns(label)), content);
        }
        IReadOnlyList<IntrinsicTextRun> runs = ResolveInFlowIntrinsicTextRuns(
            new FlexItem(element, style, 0), availableWidth, depth, includeDescendantInsets: true);
        if (runs.Count == 0) return (0D, 0D);
        double minimum = MeasureMinContentRuns(runs);
        return (minimum, Math.Max(minimum, MeasureMaxContentRuns(runs)));
    }

    private static HtmlRenderBoxStyle ApplyIntrinsicWidthValues(
        HtmlRenderBoxStyle style, double minimum, double maximum, double availableWidth, double? intrinsicAvailable = null) {
        if (!style.HasIntrinsicWidths) return style;
        HtmlRenderBoxStyle resolved = style.Clone();
        resolved.IntrinsicWidthsResolved = true;
        double contentAvailable = intrinsicAvailable ?? Math.Max(0D,
            availableWidth - style.MarginLeft - style.MarginRight - style.HorizontalInsets);
        double Resolve(HtmlRenderIntrinsicWidth value) {
            double content = value.Kind switch {
                HtmlRenderIntrinsicWidthKind.MinContent => minimum,
                HtmlRenderIntrinsicWidthKind.MaxContent => maximum,
                _ => Math.Max(minimum, Math.Min(maximum, value.Limit.HasValue
                    ? Math.Max(0D, value.Limit.Value - (style.BorderBox ? style.HorizontalInsets : 0D))
                    : contentAvailable))
            };
            // Keywords measure the content box regardless of box-sizing. Only
            // a functional fit-content argument uses the authored box edges.
            return content + (style.BorderBox ? style.HorizontalInsets : 0D);
        }
        if (style.IntrinsicWidth is { } width) {
            resolved.ExplicitWidth = Resolve(width);
            resolved.ExplicitWidthUsesPercentage = false;
        }
        if (style.IntrinsicMinWidth is { } min) {
            resolved.MinWidth = Resolve(min);
            resolved.MinWidthWithIndefiniteReference = null;
        }
        if (style.IntrinsicMaxWidth is { } max) {
            resolved.MaxWidth = Resolve(max);
            resolved.MaxWidthUsesPercentage = false;
        }
        return resolved;
    }

    /// <summary>Preserves nested authored sizes while the ancestor's width is indefinite.</summary>
    private (double Minimum, double Maximum) ResolveIntrinsicWidthContributions(
        HtmlRenderBoxStyle style, double minimum, double maximum, double availableWidth) {
        style = WithoutCyclicIntrinsicLimits(style);
        double Contribution(double available, double measured) {
            HtmlRenderBoxStyle resolved = ApplyIntrinsicWidthValues(style, minimum, maximum, availableWidth, available);
            return resolved.ExplicitWidth.HasValue && !resolved.ExplicitWidthUsesPercentage
                ? ResolveBoxWidth(availableWidth, resolved) + resolved.MarginLeft + resolved.MarginRight
                : ResolveGridMeasuredContribution(resolved, measured);
        }
        double low = Contribution(minimum, minimum);
        return (low, Math.Max(low, Contribution(maximum, maximum)));
    }

    /// <summary>A percentage of fit-content() cannot decide the width it refers to, so the property acts as if it was not set.</summary>
    private static HtmlRenderBoxStyle WithoutCyclicIntrinsicLimits(HtmlRenderBoxStyle style) {
        bool width = style.IntrinsicWidth?.LimitUsesPercentage == true;
        bool minimum = style.IntrinsicMinWidth?.LimitUsesPercentage == true;
        bool maximum = style.IntrinsicMaxWidth?.LimitUsesPercentage == true;
        if (!width && !minimum && !maximum) return style;
        style = style.Clone();
        if (width) style.IntrinsicWidth = null;
        if (minimum) style.IntrinsicMinWidth = new(HtmlRenderIntrinsicWidthKind.MinContent);
        if (maximum) style.IntrinsicMaxWidth = null;
        return style;
    }
}

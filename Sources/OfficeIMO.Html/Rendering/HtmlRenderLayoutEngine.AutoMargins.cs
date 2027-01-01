using AngleSharp.Dom;

namespace OfficeIMO.Html {

    internal sealed partial class HtmlRenderLayoutEngine {
        /// <summary>The used style of a block of the root flow that is laid out again on its own.</summary>
        private HtmlRenderBoxStyle ResolveTopLevelBlockStyle(IElement element, double containingWidth, HtmlRenderBoxStyle rootStyle) {
            HtmlRenderBoxStyle style = _styleResolver.Resolve(element, containingWidth, rootStyle);
            // The margins of a box with an intrinsic width follow from that width, which layout resolves first.
            return style.HasIntrinsicWidths ? style : ResolveNormalFlowHorizontalAutoMargins(element, style, containingWidth);
        }

        private HtmlRenderBoxStyle ResolveNormalFlowHorizontalAutoMargins(IElement element, HtmlRenderBoxStyle style, double containingWidth) {
            if (!style.MarginLeftAuto && !style.MarginRightAuto && !style.StartsAtRight) return style;
            if ((style.Display == "table" || element.LocalName.Equals("table", StringComparison.OrdinalIgnoreCase)) && !style.ExplicitWidth.HasValue) {
                // An auto-width table needs its intrinsic columns before its free space is known.
                return style;
            }

            double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
            double boxWidth = IsReplacedImageElement(element)
                ? ResolveReplacedImageBoxWidth(element, style)
                : IsFormControlElement(element.LocalName)
                    // A control has its own padding and borders, and without a width it does not fill its line as a block does.
                    ? ResolveShrinkToFitOuterWidth(element, CreateFormControlStyle(element, style), containingWidth, null, null, 0) - style.MarginLeft - style.MarginRight
                    : ResolveBoxWidth(availableWidth, style);
            double freeSpace = containingWidth - style.MarginLeft - style.MarginRight - boxWidth;
            if (freeSpace <= 0D && (!style.StartsAtRight || freeSpace >= -0.0001D)) return style;

            var resolved = style.Clone();
            ApplyHorizontalAutoMarginFreeSpace(resolved, freeSpace);
            return resolved;
        }

        /// <summary>
        /// Records the computed share separately from authored margins and float-band placement. Without automatic margins
        /// the left margin of a block in a right-to-left block gives way, so a box that is too wide extends to the left.
        /// </summary>
        private static void ApplyHorizontalAutoMarginFreeSpace(HtmlRenderBoxStyle style, double freeSpace) {
            if (style.StartsAtRight && (freeSpace < 0D || !style.MarginLeftAuto && !style.MarginRightAuto)) {
                style.MarginLeft += freeSpace;
                style.HorizontalAutoMarginLeftShare += freeSpace;
                return;
            }
            freeSpace = Math.Max(0D, freeSpace);
            double left = style.MarginLeftAuto ? (style.MarginRightAuto ? freeSpace / 2D : freeSpace) : 0D;
            double right = style.MarginRightAuto ? (style.MarginLeftAuto ? freeSpace / 2D : freeSpace) : 0D;
            style.MarginLeft += left;
            style.MarginRight += right;
            style.HorizontalAutoMarginLeftShare += left;
            style.HorizontalAutoMarginRightShare += right;
        }

        /// <summary>Restores the placement baseline before sizing a table again, including a reused style.</summary>
        private static void RemoveHorizontalAutoMarginShares(HtmlRenderBoxStyle style) {
            style.MarginLeft -= style.HorizontalAutoMarginLeftShare;
            style.MarginRight -= style.HorizontalAutoMarginRightShare;
            style.HorizontalAutoMarginLeftShare = 0D;
            style.HorizontalAutoMarginRightShare = 0D;
        }
    }
}

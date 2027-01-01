using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Every set preceding a spanner balances. Only the terminal set follows
    /// column-fill, with a declared height shared by all preceding sets.
    /// </summary>
    private double ResolveSpanningColumnHeight(IReadOnlyList<HtmlRenderFlowBlock> children,
        int count, HtmlRenderBoxStyle style, double precedingHeight, bool finalPartition) {
        double height = finalPartition && style.ColumnFill == "auto"
            ? ResolveNaturalColumnRunHeight(children) : ResolveBalancedColumnHeight(children, count);
        double? declared = ResolveDeclaredColumnContentHeight(style);
        double? maximum = style.MaxHeight.HasValue
            ? Math.Max(style.MaxHeight.Value, style.MinHeight ?? 0D)
                - (style.BorderBox ? style.VerticalInsets : 0D) : null;
        double? remaining = declared.HasValue ? declared.Value - precedingHeight
            : maximum.HasValue ? maximum.Value - precedingHeight : null;
        if (remaining.HasValue) {
            height = finalPartition && style.ColumnFill == "auto" && declared.HasValue
                ? remaining.Value : Math.Min(height, remaining.Value);
        }
        return Math.Max(0.01D, height);
    }

    /// <summary>
    /// Reuses the ordinary physical column bands at the set's actual origin,
    /// which follows from the last set with a known one. The owner retains its original context so rebuilding does not
    /// subtract the preceding sets twice.
    /// </summary>
    private ColumnPageBands? ResolveSpanningColumnPageBands(IElement owner, double width,
        HtmlRenderBoxStyle style, int count, double precedingHeight,
        HtmlRenderFlowBlock? prefix, ColumnPaginationContext? precedingOrigin, double precedingOriginHeight,
        out ColumnPaginationContext? ownerContext) {
        ColumnPageBands? ownerBands = ResolveColumnPageBands(owner, width,
            ResolveDeclaredColumnContentHeight(style), count);
        ownerContext = ownerBands?.Context;
        if (ownerContext == null) return null;
        if (prefix != null) {
            if (!TryResolveSpanningPageOrigin(prefix, precedingHeight - precedingOriginHeight, precedingOrigin ?? ownerContext, out ColumnPaginationContext terminal)) {
                _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
                    "Spanning column content retains source column allocation because its physical page origin could not be mapped safely.",
                    OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(owner),
                    "spanner physical page origin");
                ownerContext = null;
                return null;
            }
            double? declaredExtent = ResolveDeclaredColumnContentHeight(style);
            return new ColumnPageBands(this, terminal, count,
                declaredExtent.HasValue && !style.IntrinsicColumnHeightAllocation && !_columnPageBreakRegions.Contains(owner)
                    ? Math.Max(0.01D, declaredExtent.Value - precedingHeight) : null);
        }
        double remaining = ownerBands!.FirstHeight - precedingHeight;
        int page = ownerContext.PageNumber;
        double pageHeight = ownerContext.PageHeight;
        while (remaining <= 0.0001D) {
            CheckCancellation();
            ChargeLayoutOperation("spanner physical page advance");
            if (page >= _options.MaxPages)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxPages", _options.MaxPages, message: "HTML rendering exceeded the configured maximum page count.");
            pageHeight = ColumnPageHeight(++page, ownerContext.PageName);
            remaining += Math.Max(0.01D, pageHeight);
        }
        var context = ownerContext with {
            Boundary = new PagedFloatBoundary(remaining, pageHeight),
            PageHeight = pageHeight,
            PageNumber = page
        };
        double? declared = ResolveDeclaredColumnContentHeight(style);
        return new ColumnPageBands(this, context, count,
            declared.HasValue && !style.IntrinsicColumnHeightAllocation && !_columnPageBreakRegions.Contains(owner)
                ? Math.Max(0.01D, declared.Value - precedingHeight) : null);
    }
}

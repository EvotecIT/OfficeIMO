using System.Linq;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Admits only source profiles supported by the shared stable-width contained-flow owner.</summary>
    private static bool CanProjectNativeContainedTable(WordTable table, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fonts, int depth = 0) {
        EnsureNativeTableDepth(depth);
        options?.CancellationToken.ThrowIfCancellationRequested();
        OfficeXmlNode source = table.Node();
        if (source.HasDescendant(WordXml.W, "footnoteReference") || source.HasDescendant(WordXml.W, "endnoteReference"))
            return false;

        TableLayout layout = TableLayoutCache.GetLayout(table);
        NativeTableStyleDefaults tableDefaults = GetNativeTableStyleDefaults(table, defaults,
            ignoreFallbackTableStyle: options?.PdfOptions?.HasExplicitDefaultTableStyle == true);
        PdfCore.PdfTableStyle style = CreateNativeTableStyle(table, layout.Rows.Count, options, null,
            defaults, tableDefaults, layout, fonts);
        if (style.Caption != null || style.ShrinkTextToFit) return false;
        foreach (IReadOnlyList<WordTableCell> row in layout.Rows)
            foreach (WordTableCell cell in row) {
                if (IsNativeVerticalMergeContinuation(cell) || !IsNativeContainedFlowCell(cell)) continue;
                options?.CancellationToken.ThrowIfCancellationRequested();
                // Turned cells lay out text alone.
                if (GetNativeCellTextRotation(cell.TextDirection) != 0) return false;
                foreach (WordTable nested in EnumerateNativeTableCellElements(cell).OfType<WordTable>())
                    if (!CanProjectNativeContainedTable(nested, options, defaults, fonts, depth + 1)) return false;
            }
        return true;
    }

    /// <summary>Whether a cell holds a table, also one inside a content control.</summary>
    private static bool IsNativeContainedFlowCell(WordTableCell cell) =>
        cell.Node().HasDescendant(WordXml.W, "tbl") && EnumerateNativeTableCellElements(cell).Any(element => element is WordTable);

    /// <summary>
    /// Keeps source percentage widths relative until the shared owner knows the actual
    /// containing cell frame. Body-only legacy text-margin translations do not
    /// apply to this already resolved physical cell frame.
    /// </summary>
    private static void ApplyNativeContainedTablePercentageWidth(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) {
        OfficeXmlNode source = table.PropertiesNode().WChild("tblW");
        if (source.IsNone || ResolveNativeTablePreferredWidthType(source) != "pct" ||
            !GetNativeTablePreferredWidthPercent(source).HasValue) {
            // A valid absolute or automatic source width owns its normal sizing policy.
            if (source.Exists && (ResolveNativeTablePreferredWidthType(source) == "auto" ||
                GetNativeTablePreferredWidth(source, null).HasValue)) return;
            source = defaults.PreferredWidth;
        }
        if (source.IsNone || ResolveNativeTablePreferredWidthType(source) != "pct" ||
            GetNativeTablePreferredWidthPercent(source) is not { } fraction) return;
        var (leftBorder, rightBorder) = GetNativeTableOuterBorderInsets(layout, style);
        style.FrameWidthAdjustment = -leftBorder - rightBorder;
        // The declared outer width includes the separate-border spacing envelope.
        // This adjustment follows percentage scaling, just as it does for an
        // absolute fixed width in ApplyNativeFixedTableMinimumWidths.
        style.ResolvedWidthAdjustment = style.BorderFrame != null
            ? -2D * style.CellSpacing.ToPoints() : 0D;
        if (style.AutoFitColumns) {
            style.PreferredWidth = null;
            style.PreferredWidthFraction = fraction;
            style.PreserveWidth = true;
            style.AutoFitWidthUsesContentMinimum = style.CellSpacing.ToPoints() <= 0D;
            List<double?> sourcePreferences = CreateNativeAutoFitColumnPreferences(layout);
            if (sourcePreferences.Count > 0 && sourcePreferences.All(value => value is > 0D)) {
                // Fully authored cell boxes in a percentage frame reserve their
                // physical margins before the stored source preferences shrink.
                // Automatic/null columns keep their ordinary content allocation.
                style.AutoFitColumnPreferredWidthPoints = sourcePreferences;
                style.ColumnWidthWeights = null;
                style.MaxWidth = null;
                style.MaxWidthFraction = fraction;
                style.AutoFitWidthUsesContentMinimum = true;
                style.PreserveAuthoredPreferencesAtWidthLimit = true;
            }
        } else {
            style.MaxWidth = null;
            style.MaxWidthFraction = fraction;
            style.PreserveWidth = true;
            style.AllowWidthBeyondFrame = true;
        }
    }
}

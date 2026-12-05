using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    /// <param name="detectedTables">Tables whose borders account for stroked primitives.</param>
    /// <param name="parsedPrimitives">
    /// Identity-transform primitives this read already parsed, from <see cref="IdentityVisualPrimitiveMemo.PrimitivesForVisibleCounts"/>;
    /// they are counted in place of parsing the page content again.
    /// </param>
    internal (int TotalCount, int UnrepresentedCount) GetVisibleVisualPrimitiveCounts(
        IReadOnlyList<PdfStructuredTable> detectedTables,
        IReadOnlyList<PdfPageVisualPrimitive>? parsedPrimitives = null) {
        (double Width, double Height) size = GetVisualPageSize();
        int totalCount = 0;
        int unrepresentedCount = 0;
        // Keep only scalar geometry; the parser's path command buffers are borrowed.
        var tableStrokeSamples = GetRotationDegrees() is 90 or 270 && detectedTables.Count <= 128
            ? new List<TableStrokeSample>() : null;
        var textOutputBudget = CreateTextOutputBudget();
        var visibilityBudget = new VisualGeometryBudget();
        var patternPaintCache = new Dictionary<PdfPageTilingPatternResource, bool>();
        // Every primitive is clipped to the same page rectangle; build it once, outside the budget.
        VisualPath[]? pageClip = IsFinite(size.Width) && IsFinite(size.Height) && size.Width > 0D && size.Height > 0D &&
            VisualPath.Rectangle(0D, 0D, size.Width, size.Height, OfficeTransform.Identity, new VisualGeometryBudget()) is { } pageRectangle
            ? new[] { pageRectangle }
            : null;
        // Table boundaries depend only on the table and the page mapping; read them once per table, not per primitive.
        var tableBoundaries = new (double[] Vertical, double[] Horizontal)?[detectedTables.Count];
        var tilingPatternResourceCache = new TilingPatternResourceCache();
        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        var activeForms = new HashSet<PdfStream>();
        var pageContentBudget = new PageContentBudget(this);
        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        if (content.Length > 0) {
            PdfPageInvokedResourceNames invokedResources = GetRootInvokedResourceNames(content, pageResources);
            if (!invokedResources.HasVectorPaint && !invokedResources.HasObjectPaint &&
                !HasIndirectPaintResources(pageResources)) return (0, 0);
            if (parsedPrimitives is not null) {
                for (int index = 0; index < parsedPrimitives.Count; index++) Visit(parsedPrimitives[index]);
            } else CollectVisualPrimitivesAndForms(
                content,
                pageResources,
                GetVisualPageTransform(),
                size.Width,
                size.Height,
                Visit,
                activeForms,
                retainPrimitiveData: false,
                type3ImageVisitor: static (_, _, _) => { },
                tilingPatternResourceCache: tilingPatternResourceCache,
                textOutputBudget: textOutputBudget,
                pageContentBudget: pageContentBudget,
                invokedResourceNames: invokedResources,
                contentOrderPrefix: PdfContentOrderKey.Root);
        }

        if (tableStrokeSamples is not null) {
            unrepresentedCount = CountWithPhysicalTableFrames(tableStrokeSamples, detectedTables, unrepresentedCount);
        }
        return (totalCount, unrepresentedCount);

        void Visit(PdfPageVisualPrimitive primitive) {
            if (!IsVisibleVisualPrimitive(primitive, size.Width, size.Height, visibilityBudget, patternPaintCache, pageClip)) return;
            totalCount++;
            bool inferredBorder = IsRepresentedByDetectedTableBorder(primitive, detectedTables, tableBoundaries);
            if (!inferredBorder) {
                unrepresentedCount++;
            }
            if (tableStrokeSamples is not null) {
                if (tableStrokeSamples.Count < MaximumTableStrokeSamples) {
                    tableStrokeSamples.Add(new TableStrokeSample(primitive, inferredBorder));
                } else tableStrokeSamples = null;
            }
        }
    }

    private bool IsRepresentedByDetectedTableBorder(
        PdfPageVisualPrimitive primitive,
        IReadOnlyList<PdfStructuredTable> detectedTables,
        (double[] Vertical, double[] Horizontal)?[] tableBoundaries) {
        bool hasFill = primitive.FillColor.HasValue ||
            primitive.FillGradient != null ||
            primitive.FillRadialGradient != null ||
            primitive.FillTilingPattern != null;
        bool hasStroke = primitive.StrokeWidth > 0D &&
            (primitive.StrokeColor.HasValue ||
             primitive.StrokeGradient != null ||
             primitive.StrokeRadialGradient != null ||
             primitive.StrokeTilingPattern != null);
        if (hasFill || !hasStroke) return false;

        const double minimumHorizontalPadding = 8D;
        const double maximumHorizontalPadding = 48D;
        int rotationDegrees = GetRotationDegrees();
        double primitiveLeft = primitive.X;
        double primitiveTop = primitive.Y;
        double primitiveRight = primitive.X + primitive.Width;
        double primitiveBottom = primitive.Y + primitive.Height;
        for (int tableIndex = 0; tableIndex < detectedTables.Count; tableIndex++) {
            PdfStructuredTable table = detectedTables[tableIndex];
            if (table.Columns.Count == 0 || table.YTop <= table.YBottom) continue;
            bool axesSwapped = !PdfTableColumnGeometry.HasHorizontalProgression(table.Columns,
                static column => column.VisualBounds, rotationDegrees is 0 or 180);
            double minimumVerticalPadding = axesSwapped ? 32D : 12D;
            double maximumVerticalPadding = axesSwapped ? 48D : 24D;
            if (tableBoundaries[tableIndex] is not { } boundaries) {
                GetVisualTableBoundaries(table, out double[] vertical, out double[] horizontal);
                tableBoundaries[tableIndex] = boundaries = (vertical, horizontal);
            }
            double[] verticalBoundaries = boundaries.Vertical;
            double[] horizontalBoundaries = boundaries.Horizontal;
            if (verticalBoundaries.Length < 2 || horizontalBoundaries.Length < 2) continue;
            double tableLeft = verticalBoundaries[0];
            double tableRight = verticalBoundaries[verticalBoundaries.Length - 1];
            double tableTop = horizontalBoundaries[0];
            double tableBottom = horizontalBoundaries[horizontalBoundaries.Length - 1];
            double strokeTolerance = primitive.StrokeWidth / 2D;
            double horizontalTolerance = Math.Max(
                minimumHorizontalPadding,
                Math.Min(maximumHorizontalPadding, (tableRight - tableLeft) / Math.Max(1, verticalBoundaries.Length - 1) * 0.75D));
            double verticalTolerance = Math.Max(
                minimumVerticalPadding,
                Math.Min(maximumVerticalPadding, (tableBottom - tableTop) / Math.Max(1, horizontalBoundaries.Length - 1) * 0.75D));
            horizontalTolerance = Math.Max(horizontalTolerance, strokeTolerance);
            verticalTolerance = Math.Max(verticalTolerance, strokeTolerance);
            bool horizontalMatch = primitiveLeft >= tableLeft - horizontalTolerance &&
                primitiveRight <= tableRight + horizontalTolerance;
            bool topDownVerticalMatch = primitiveTop >= tableTop - verticalTolerance &&
                primitiveBottom <= tableBottom + verticalTolerance;
            if (!horizontalMatch || !topDownVerticalMatch) continue;

            double averageColumnWidth = Math.Max(1D, (tableRight - tableLeft) / Math.Max(1, verticalBoundaries.Length - 1));
            double averageRowHeight = Math.Max(1D, (tableBottom - tableTop) / Math.Max(1, horizontalBoundaries.Length - 1));
            double lineTolerance = Math.Max(2D, primitive.StrokeWidth * 2D);
            double rowBoundaryTolerance = Math.Max(
                lineTolerance,
                Math.Min(verticalTolerance, averageRowHeight * 0.25D));
            double rectangleRowBoundaryTolerance = axesSwapped
                ? Math.Max(rowBoundaryTolerance, verticalTolerance)
                : rowBoundaryTolerance;
            bool horizontalBorder = primitive.Height <= lineTolerance &&
                primitive.Width >= averageColumnWidth * 0.5D &&
                IsNearBoundary((primitiveTop + primitiveBottom) / 2D, horizontalBoundaries, rowBoundaryTolerance);
            bool verticalBorder = primitive.Width <= lineTolerance &&
                primitive.Height >= averageRowHeight * 0.5D &&
                IsNearBoundary((primitiveLeft + primitiveRight) / 2D, verticalBoundaries, horizontalTolerance);
            bool cellBorderRectangle = primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle &&
                primitive.Width >= averageColumnWidth * 0.5D &&
                primitive.Height <= (axesSwapped ? tableBottom - tableTop + verticalTolerance : averageRowHeight * 2.5D) &&
                IsNearBoundary(primitiveTop, horizontalBoundaries, rectangleRowBoundaryTolerance) &&
                IsNearBoundary(primitiveBottom, horizontalBoundaries, rectangleRowBoundaryTolerance) &&
                ((IsNearBoundary(primitiveLeft, verticalBoundaries, horizontalTolerance) &&
                  IsNearBoundary(primitiveRight, verticalBoundaries, horizontalTolerance)) ||
                 (primitiveLeft <= tableLeft + horizontalTolerance &&
                  primitiveRight >= tableRight - horizontalTolerance));
            if (horizontalBorder || verticalBorder || cellBorderRectangle) return true;
        }
        return false;
    }

    private void GetVisualTableBoundaries(
        PdfStructuredTable table,
        out double[] verticalBoundaries,
        out double[] horizontalBoundaries) {
        if (table.VisualBounds is not null && table.Columns.All(static column => column.VisualBounds is not null)) {
            GetRestoredVisualTableBoundaries(table, out verticalBoundaries, out horizontalBoundaries);
            return;
        }
        var vertical = new List<double>();
        var horizontal = new List<double>();
        double tableLeft = table.Columns[0].From;
        double tableRight = table.Columns[table.Columns.Count - 1].To;
        double averageRowHeight = (table.YTop - table.YBottom) / Math.Max(1, table.HasRuledBounds ? table.Rows.Count : table.Rows.Count - 1);
        double firstRowBoundary = table.HasRuledBounds ? table.YTop : table.YTop + averageRowHeight / 2D;
        double lastRowBoundary = table.HasRuledBounds ? table.YBottom : table.YBottom - averageRowHeight / 2D;
        var columnBoundaries = new HashSet<double>();
        for (int index = 0; index < table.Columns.Count; index++) {
            columnBoundaries.Add(table.Columns[index].From);
            columnBoundaries.Add(table.Columns[index].To);
        }
        foreach (double x in columnBoundaries) {
            AddVisualBoundary(x, lastRowBoundary, x, firstRowBoundary, vertical, horizontal);
        }
        int rowCount = Math.Max(1, table.Rows.Count);
        for (int index = 0; index <= rowCount; index++) {
            double y = firstRowBoundary - index * averageRowHeight;
            AddVisualBoundary(tableLeft, y, tableRight, y, vertical, horizontal);
        }
        verticalBoundaries = vertical.Distinct().OrderBy(static value => value).ToArray();
        horizontalBoundaries = horizontal.Distinct().OrderBy(static value => value).ToArray();
    }

    private static void GetRestoredVisualTableBoundaries(PdfStructuredTable table,
        out double[] verticalBoundaries, out double[] horizontalBoundaries) {
        bool horizontalColumns = PdfTableColumnGeometry.HasHorizontalProgression(table.Columns,
            static column => column.VisualBounds, true);
        PdfLogicalVisualBounds bounds = table.VisualBounds!;
        var columnBoundaries = new List<double>();
        foreach (PdfStructuredTableColumn column in table.Columns) {
            PdfLogicalVisualBounds strip = column.VisualBounds!;
            columnBoundaries.Add(horizontalColumns ? strip.Left : strip.Top);
            columnBoundaries.Add(horizontalColumns ? strip.Right : strip.Bottom);
        }
        double from = horizontalColumns ? bounds.Top : bounds.Left;
        double to = horizontalColumns ? bounds.Bottom : bounds.Right;
        double rowHeight = (to - from) / Math.Max(1, table.Rows.Count - 1);
        double[] rows = Enumerable.Range(0, Math.Max(1, table.Rows.Count) + 1)
            .Select(index => from - rowHeight / 2D + index * rowHeight).ToArray();
        double[] columns = columnBoundaries.Distinct().OrderBy(static value => value).ToArray();
        verticalBoundaries = horizontalColumns ? columns : rows;
        horizontalBoundaries = horizontalColumns ? rows : columns;
    }

    private void AddVisualBoundary(
        double x1,
        double y1,
        double x2,
        double y2,
        List<double> vertical,
        List<double> horizontal) {
        PdfVisualBounds bounds = TransformBoundsToVisual(
            Math.Min(x1, x2),
            Math.Min(y1, y2),
            Math.Max(x1, x2),
            Math.Max(y1, y2));
        if (bounds.Width <= bounds.Height) vertical.Add((bounds.Left + bounds.Right) / 2D);
        else horizontal.Add((bounds.Top + bounds.Bottom) / 2D);
    }

    private static bool IsNearBoundary(double value, double[] boundaries, double tolerance) {
        for (int index = 0; index < boundaries.Length; index++) {
            if (Math.Abs(value - boundaries[index]) <= tolerance) return true;
        }
        return false;
    }
}

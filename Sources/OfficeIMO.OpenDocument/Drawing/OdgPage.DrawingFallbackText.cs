using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgPage {
    private const int MaximumFallbackCells = 4096;

    /// <summary>Draws the words of an object that has no projection of its own, such as a table, formula or chart.</summary>
    private static bool TryProjectFallbackText(OdgDocument document, OdgShape shape, OfficeDrawing drawing, OfficeTransform transform, CancellationToken cancellationToken) {
        string Read(XElement element) => string.Join("\n", OdfTextOutsideBlocks.ReadAll(document, element, string.Empty, cancellationToken)
            // Comments and descriptions are not part of the picture.
            .Where(static item => item.Source.Name != OdfNamespaces.Svg + "title" && item.Source.Name != OdfNamespaces.Svg + "desc" &&
                !item.Source.Ancestors(OdfNamespaces.Office + "annotation").Any()).Select(static item => item.Text));
        XElement? table = shape.Element.Element(OdfNamespaces.Table + "table");
        List<List<string>> rows = table == null
            ? new List<List<string>> { new List<string> { Read(shape.Element) } }
            : table.Descendants(OdfNamespaces.Table + "table-row").Where(row => row.Ancestors(OdfNamespaces.Table + "table").First() == table)
                .Select(row => row.Elements().Where(static cell => cell.Name == OdfNamespaces.Table + "table-cell" || cell.Name == OdfNamespaces.Table + "covered-table-cell")
                    .Take(MaximumFallbackCells + 1).Select(Read).ToList()).ToList();
        if (rows.Sum(static row => (long)row.Count) > MaximumFallbackCells || rows.All(static row => row.All(string.IsNullOrWhiteSpace))) return false;

        OfficeRect bounds = shape.ReadDeclaredBounds();
        double width = bounds.Width.ToPoints(), height = bounds.Height.ToPoints();
        if (width <= 0D || height <= 0D) return false;
        var local = new OfficeDrawing(width, height);
        CopyDrawingResources(drawing, local);
        // A hair less than an equal share, because the rounded cells must not end outside the drawing.
        const double Share = 1D - 1E-9D;
        double cellHeight = height / rows.Count * Share;
        for (int row = 0; row < rows.Count; row++) {
            double cellWidth = width / Math.Max(1, rows[row].Count) * Share;
            for (int column = 0; column < rows[row].Count; column++)
                if (!string.IsNullOrWhiteSpace(rows[row][column])) local.AddText(rows[row][column], column * cellWidth, row * cellHeight, cellWidth, cellHeight, wrapText: true, shrinkToFit: true);
        }
        drawing.AddEffectDrawing(local, OfficeTransform.Translate(bounds.Left.ToPoints(), bounds.Top.ToPoints()).Then(transform));
        return true;
    }

    /// <summary>Counts the comments of a page, which a drawing does not show.</summary>
    private void ReportComments(OdfConversionReport report) {
        int comments = Element.Descendants(OdfNamespaces.Office + "annotation").Count();
        if (comments > 0) report.Add("annotations", OdfConversionMappingStatus.Skipped, comments, "Comments are preserved in ODG but are not drawn on the page.");
    }
}

namespace OfficeIMO.Pdf;

/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed partial class PdfReadPage {
    private void ReadAnnotationPathGeometryMetadata(
        PdfDictionary annotation,
        out IReadOnlyList<double> quadPoints,
        out IReadOnlyList<double> lineCoordinates,
        out IReadOnlyList<double> vertices,
        out IReadOnlyList<IReadOnlyList<double>> inkList,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        quadPoints = TryReadAnnotationQuadPoints(annotation, cancellationToken) ?? Array.Empty<double>();
        lineCoordinates = TryReadEvenNumberArray(annotation, "L", minimumCount: 4, requiredMultiple: 4, cancellationToken) ?? Array.Empty<double>();
        vertices = TryReadEvenNumberArray(annotation, "Vertices", minimumCount: 4, requiredMultiple: 2, cancellationToken) ?? Array.Empty<double>();
        System.Collections.ObjectModel.ReadOnlyCollection<IReadOnlyList<double>>? parsedInkList = TryReadInkList(annotation, cancellationToken);
        inkList = parsedInkList != null
            ? parsedInkList
            : Array.Empty<IReadOnlyList<double>>();
    }

    private double[]? TryReadAnnotationQuadPoints(PdfDictionary annotation, CancellationToken cancellationToken) =>
        TryReadEvenNumberArray(annotation, "QuadPoints", minimumCount: 8, requiredMultiple: 8, cancellationToken);

    private IReadOnlyList<PdfSelectionQuad>? ReadLinkQuadRegions(PdfDictionary annotation,
        (double X1, double Y1, double X2, double Y2) rectangle, CancellationToken cancellationToken) {
        double[]? points = TryReadAnnotationQuadPoints(annotation, cancellationToken);
        if (points is null) return null;

        // A point outside the normalized annotation rectangle invalidates the entire QuadPoints array.
        for (int index = 0; index < points.Length; index += 2) {
            cancellationToken.ThrowIfCancellationRequested();
            if (points[index] < rectangle.X1 || points[index] > rectangle.X2 ||
                points[index + 1] < rectangle.Y1 || points[index + 1] > rectangle.Y2) return null;
        }

        var regions = new List<PdfSelectionQuad>(points.Length / 8);
        var unique = points.Length > 8
            ? new HashSet<(PdfSelectionPoint, PdfSelectionPoint, PdfSelectionPoint, PdfSelectionPoint)>()
            : null;
        var corners = new PdfSelectionPoint[4];
        for (int offset = 0; offset < points.Length; offset += 8) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int corner = 0; corner < corners.Length; corner++) {
                int index = offset + corner * 2;
                corners[corner] = new PdfSelectionPoint(points[index], points[index + 1]);
            }
            // An unusable enclosed quad can leave part of the link unrepresented. Keep its standalone entry.
            if (PdfSelectionQuad.FromUnorderedCorners(corners) is not { } quad) return Array.Empty<PdfSelectionQuad>();
            if (unique == null || unique.Add((quad.TopLeft, quad.TopRight, quad.BottomRight, quad.BottomLeft))) {
                regions.Add(quad);
            }
        }
        return regions.AsReadOnly();
    }

    private double[]? TryReadEvenNumberArray(PdfDictionary dictionary, string key, int minimumCount, int requiredMultiple, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfArray? array = ResolveArray(dictionary.Items.TryGetValue(key, out PdfObject? value) ? value : null);
        if (array == null ||
            array.Items.Count < minimumCount ||
            array.Items.Count % requiredMultiple != 0) {
            return null;
        }

        var values = new double[array.Items.Count];
        for (int i = 0; i < array.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(array.Items[i]) is not PdfNumber number ||
                !IsFinite(number.Value)) {
                return null;
            }

            values[i] = number.Value;
        }

        return values;
    }

    private System.Collections.ObjectModel.ReadOnlyCollection<IReadOnlyList<double>>? TryReadInkList(PdfDictionary annotation, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfArray? inkList = ResolveArray(annotation.Items.TryGetValue("InkList", out PdfObject? inkListObject) ? inkListObject : null);
        if (inkList == null || inkList.Items.Count == 0) {
            return null;
        }

        var paths = new List<IReadOnlyList<double>>();
        for (int i = 0; i < inkList.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfArray? path = ResolveArray(inkList.Items[i]);
            if (path == null ||
                path.Items.Count < 4 ||
                path.Items.Count % 2 != 0) {
                return null;
            }

            var coordinates = new double[path.Items.Count];
            for (int coordinateIndex = 0; coordinateIndex < path.Items.Count; coordinateIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (ResolveObject(path.Items[coordinateIndex]) is not PdfNumber coordinate ||
                    !IsFinite(coordinate.Value)) {
                    return null;
                }

                coordinates[coordinateIndex] = coordinate.Value;
            }

            paths.Add(coordinates);
        }

        return paths.Count == 0 ? null : paths.AsReadOnly();
    }
}

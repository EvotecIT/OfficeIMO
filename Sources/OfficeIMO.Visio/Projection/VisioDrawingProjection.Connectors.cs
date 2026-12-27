using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal sealed partial class VisioDrawingProjection {
    private void ProjectConnector(VisioPage page, OfficeDrawing drawing, VisioConnector connector,
        VisioRenderProjection projection, VisioNativeTextStyleResolver styles, string location) {
        List<(double X, double Y)> cached = VisioConnectorGeometry.GetPoints(connector);
        ChargePoints(cached.Count);
        List<OfficePoint> points = cached.Select(point => {
            (double x, double y) = projection.PagePoint(point.X, point.Y); return new OfficePoint(x, y);
        }).ToList();
        double weight = Math.Max(connector.LineWeight * projection.PhysicalDensity, VisioLineRendering.HairlineWidth);
        ProjectConnectorOutlines(drawing, connector, projection, weight, location);
        if (!string.IsNullOrEmpty(connector.Label)) {
            VisioRenderConnectorLabelPlacement label = VisioRenderLabelLayout.ResolveUnadjusted(connector, cached, projection);
            (double cx, double cy) = VisioConnectorGeometry.GetLabelCenter(connector, label.X, label.Y, label.Width, label.Height, projection.DrawingToPhysical);
            (double x, double y) = projection.PagePoint(cx, cy);
            ProjectText(drawing, connector.Label!, VisioTextBackground.Effective(connector),
                VisioRichTextProjection.Create(page, connector, 72D, _token, styles), x, y,
                label.Width * projection.GeometryDensity, label.Height * projection.GeometryDensity,
                VisioConnectorLabelFrame.ResolveAngle(connector), 9D, location);
        }
        bool ambiguousNativeRoute = connector.NativeGeometry?.AppliesTo(connector) == true && !connector.NativeGeometry.TryGetPoints(connector, out _);
        _report.Add("VISIO_DRAWING_CONNECTOR_ROUTE", ambiguousNativeRoute
            ? "Native outlines are projected separately; cached endpoints provide the route for labels and arrows where multiple outlines do not identify a unique route."
            : "Cached connector routes and label anchors are projected without ShapeSheet recalculation or collision adjustment.",
            ambiguousNativeRoute ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.None, location);
        // Padded pieces along the route are the link target; a thin line alone would be hard to activate.
        double reach = Math.Max(weight * 2D, 3D);
        if (connector.HyperlinkList.Count > 0) ProjectLinks(drawing, connector.HyperlinkList, RouteLinkAreas(points, reach), location);
        ReportShapeData(connector.ShapeData.Count + connector.Data.Count, location);
        if (connector.PreservedShapeChildren.Any(entry => entry.RawElement != null))
            _report.Add("VISIO_DRAWING_CONNECTOR_CONTENT", "Opaque connector children are retained in the source but are not projected.", OfficeConversionLossKind.Omission, location);
    }

    private void ProjectConnectorOutlines(OfficeDrawing drawing, VisioConnector connector, VisioRenderProjection projection,
        double weight, string location) {
        List<VisioShapeGeometryPath> paths = VisioLineRendering.GetOutlines(connector, projection.DrawingToPhysical, out List<VisioArrowOutline> arrows, out bool native);
        if (!native && connector.NativeGeometry?.AppliesTo(connector) == true)
            _report.Add("VISIO_DRAWING_CONNECTOR_GEOMETRY", "Cached endpoints replace native connector geometry that the shared geometry owner cannot project.", OfficeConversionLossKind.Approximation, location);
        if (paths.Any(path => path.HasFlattenedCurves))
            _report.Add("VISIO_DRAWING_CURVES", "Connector spline and NURBS rows are flattened by the shared Visio geometry owner; arcs and Bezier rows remain exact curves.", OfficeConversionLossKind.Approximation, location);
        OfficePoint Map(double x, double y) {
            (double px, double py) = projection.PagePoint(x, y);
            return new OfficePoint(px, py);
        }
        if (CastsShadow(connector.Shadow, location))
            ProjectShadow(drawing, VisioShadowOutlines.Create(connector, paths, arrows), Map, Center(paths, Map), projection, location);
        List<VisioShapeGeometryPath> filled = VisioConnectorGeometry.GetFilledOutlines(connector, paths);
        if (filled.Count > 0) {
            if (connector.LoadedFillPattern != 1)
                _report.Add("VISIO_DRAWING_CONNECTOR_FILL", "The cached foreground color replaces a non-solid connector fill.", OfficeConversionLossKind.Approximation, location);
            var commands = new List<OfficePathCommand>();
            foreach (VisioShapeGeometryPath path in filled) {
                ChargePoints(path.Points.Count);
                AppendFillContour(commands, path, CreateCommands(path, Map, path.IsClosed));
            }
            AddPath(drawing, commands, new FillPaint(connector.LoadedFillColor, null, null, default), null, 0, null);
        }
        bool visible = VisioConnectorGeometry.HasVisibleLine(connector);
        foreach (VisioShapeGeometryPath path in paths.Where(path => !path.NoLine)) {
            ChargePoints(path.Points.Count);
            if (visible) AddPath(drawing, CreateCommands(path, Map, path.IsClosed), default, connector.LineColor, weight,
                VisioLineRendering.GetDashes(connector.LinePattern, weight, roundCaps: true), rounded: true);
        }
        if (visible) ProjectArrows(drawing, arrows, connector.LineColor, projection, Map, location);
    }

    private static void AddArrow(OfficeDrawing drawing, VisioArrowOutline arrow, OfficeColor color, VisioRenderProjection projection, Func<double, double, OfficePoint> map) {
        List<OfficePathCommand> commands = CreateCommands(arrow.Path, map, arrow.Path.IsClosed);
        if (arrow.Filled) AddPath(drawing, commands, new FillPaint(color, null, null, default), null, 0, null);
        else AddPath(drawing, commands, default, color, Math.Max(arrow.StrokeWidth * projection.GeometryDensity, VisioLineRendering.HairlineWidth), null, rounded: true);
    }

    private void ProjectArrows(OfficeDrawing drawing, List<VisioArrowOutline> arrows, OfficeColor color, VisioRenderProjection projection,
        Func<double, double, OfficePoint> map, string location) {
        foreach (VisioArrowOutline arrow in arrows) {
            ChargePoints(arrow.Path.Points.Count);
            AddArrow(drawing, arrow, color, projection, map);
            if (!arrow.IsNative)
                _report.Add("VISIO_DRAWING_ARROW_KIND", $"Arrow kind {arrow.Kind} is drawn as a filled triangle.", OfficeConversionLossKind.Approximation, location);
        }
    }
}

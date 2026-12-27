using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal sealed partial class VisioDrawingProjection {
    private readonly VisioDrawingOptions _options;
    private readonly VisioDrawingConversionReport _report;
    private readonly CancellationToken _token;
    private readonly VisioInheritedGeometryBudget _inheritedGeometry;
    private int _shapes, _points;
    private long _imagePixels, _imageBytes;

    private VisioDrawingProjection(VisioDrawingOptions options, VisioDrawingConversionReport report, CancellationToken token, bool withShadows) {
        _options = options; _report = report; _token = token; _withShadows = withShadows;
        _inheritedGeometry = new VisioInheritedGeometryBudget(options.MaxGeometryPoints);
    }

    internal OfficeDrawing Project(VisioPage page, int ordinal) {
        _token.ThrowIfCancellationRequested();
        VisioRenderProjection projection = VisioRenderProjection.Create(page, 72D);
        // Preview surfaces impose a minimum size. Diagram pages retain the actual physical dimensions.
        var drawing = new OfficeDrawing(page.WidthInches * projection.GeometryDensity, page.HeightInches * projection.GeometryDensity);
        drawing.Fonts.AddRange(_options.Fonts);
        drawing.TextShapingProvider = _options.TextShapingProvider;
        drawing.TextShapingLanguage = _options.TextShapingLanguage;
        string location = $"page:{ordinal}:{page.Name}";
        _report.Add("VISIO_DRAWING_PAGE", "Physical page dimensions and cached drawing scale are projected in points.", OfficeConversionLossKind.None, location);
        var imageDiagnostics = new List<OfficeDiagnostic>();
        foreach (VisioPage contentPage in VisioBackgroundComposition.Resolve(page, _token, imageDiagnostics, location, _options.MaxPages)) {
            bool background = !ReferenceEquals(contentPage, page);
            string contentLocation = background ? location + ":background:" + contentPage.Id + ":" + contentPage.Name : location;
            if (background) _report.Add("VISIO_DRAWING_BACKGROUND", "Cached background content is composed at its own physical scale behind the page.", OfficeConversionLossKind.None, contentLocation);
            ProjectContent(contentPage, drawing, VisioRenderProjection.CreateForContent(contentPage, page, 72D), imageDiagnostics, contentLocation);
        }
        foreach (OfficeDiagnostic diagnostic in imageDiagnostics)
            _report.Add(diagnostic.Code, diagnostic.Message, diagnostic.LossKind, diagnostic.Location ?? location);
        _token.ThrowIfCancellationRequested();
        return drawing;
    }

    private void ProjectContent(VisioPage page, OfficeDrawing drawing, VisioRenderProjection projection,
        List<OfficeDiagnostic> imageDiagnostics, string location) {
        if (page.Comments.Count > 0 || page.PreservedPageContentElements.Count > 0 || page.PreservedShapesContainerElements.Count > 0)
            _report.Add("VISIO_DRAWING_PAGE_CONTENT", "Comments and opaque page content are retained in the source but are not projected.", OfficeConversionLossKind.Omission, location);
        var visibility = new VisioRenderLayerVisibility(page, _options.LayerMode);
        var styles = new VisioNativeTextStyleResolver(page.OwnerDocument, _token, imageDiagnostics, location);
        var pending = new Stack<(VisioShape Shape, bool Entered)>();
        foreach ((VisioShape? root, VisioConnector? connector) in page.InDrawingOrder()) {
            if (root != null) { pending.Push((root, false)); ProjectPending(); }
            else if (connector != null) {
                ChargeShape(); string connectorLocation = location + ":connector:" + connector.Id;
                if (visibility.IsVisible(connector)) ProjectConnector(page, drawing, connector, projection, styles, connectorLocation);
                else _report.Add("VISIO_DRAWING_LAYER_EXCLUDED", "The connector is excluded by the selected layer policy.", OfficeConversionLossKind.None, connectorLocation);
            }
        }

        void ProjectPending() {
            while (pending.Count > 0) {
                (VisioShape shape, bool entered) = pending.Pop();
                (bool visible, bool overMembers) = VisioLineRendering.GetGroupDisplay(shape);
                if (!entered) {
                    ChargeShape();
                    if (overMembers) { pending.Push((shape, true)); PushMembers(shape); continue; }
                }
                string shapeLocation = location + ":shape:" + shape.Id;
                if (!visible) { }
                else if (visibility.IsVisible(shape)) ProjectShape(page, drawing, shape, projection, styles, imageDiagnostics, shapeLocation);
                else _report.Add("VISIO_DRAWING_LAYER_EXCLUDED", "The shape is excluded by the selected layer policy; its children are considered independently.", OfficeConversionLossKind.None, shapeLocation);
                if (!entered) PushMembers(shape);
            }
        }

        void PushMembers(VisioShape shape) {
            for (int index = shape.Children.Count - 1; index >= 0; index--) pending.Push((shape.Children[index], false));
        }
    }

    private void ChargeShape() {
        _token.ThrowIfCancellationRequested();
        if (_shapes >= _options.MaxShapes) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxShapes", _options.MaxShapes, message: "Visio shape and connector count exceeds MaxShapes.");
        _shapes++;
    }

    private void ChargePoints(int count) {
        _token.ThrowIfCancellationRequested();
        if (count > _options.MaxGeometryPoints - _points) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxGeometryPoints", _options.MaxGeometryPoints, message: "Visio projected geometry exceeds MaxGeometryPoints.");
        _points += count;
    }

    private void ChargeImagePixels(OfficeRasterImage image) {
        _token.ThrowIfCancellationRequested();
        long count = (long)image.Width * image.Height;
        if (count > _options.MaxTotalImagePixels - _imagePixels) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxTotalImagePixels", _options.MaxTotalImagePixels, message: "Visio decoded image instances exceed MaxTotalImagePixels.");
        _imagePixels += count;
    }

    private void ChargeImageBytes(byte[] bytes) {
        _token.ThrowIfCancellationRequested();
        if (bytes.LongLength > _options.MaxTotalImageBytes - _imageBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxTotalImageBytes", _options.MaxTotalImageBytes, message: "Visio projected image payloads exceed MaxTotalImageBytes.");
        _imageBytes += bytes.LongLength;
    }
}

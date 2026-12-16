namespace OfficeIMO.Visio;

/// <summary>Short page-building forms for tests that set up a page inline.</summary>
internal static class VisioTestPageExtensions {
    internal static VisioDocument AddPageWith(this VisioDocument document, string name, Action<VisioPage> configure) {
        configure(document.AddPage(name));
        return document;
    }

    internal static VisioDocument GetPageWith(this VisioDocument document, string name, Action<VisioPage> configure) {
        configure(document.GetPage(name));
        return document;
    }

    internal static VisioDocument GetPageWith(this VisioDocument document, int index, Action<VisioPage> configure) {
        configure(document.Pages[index]);
        return document;
    }

    internal static VisioDocument GetOrAddPageWith(this VisioDocument document, string name, Action<VisioPage> configure) {
        configure(document.GetOrAddPage(name));
        return document;
    }

    internal static VisioConnector ConnectIds(this VisioPage page, string fromId, string toId, VisioSide fromSide = VisioSide.Auto, VisioSide toSide = VisioSide.Auto,
        Action<VisioConnector>? configure = null) {
        VisioConnector connector = page.AddConnector(page.RequireShape(fromId), page.RequireShape(toId), ConnectorKind.Dynamic, fromSide, toSide);
        configure?.Invoke(connector);
        return connector;
    }

    internal static VisioPage GetShapeWith(this VisioPage page, string id, Action<VisioShape> configure) {
        configure(page.RequireShape(id));
        return page;
    }

    internal static OfficeConversionResult<IReadOnlyList<OfficeDrawing>, VisioDrawingConversionReport> ToDrawingsResult(this VisioDocument document,
        VisioDrawingOptions? options = null) => VisioDrawingExtensions.ConvertToDrawings(document, VisioDrawingOptions.Snapshot(options), default);

    internal static OfficeConversionResult<OfficeDrawing, VisioDrawingConversionReport> ToDrawingResult(this VisioPage page, VisioDrawingOptions? options = null) =>
        VisioDrawingExtensions.ConvertToDrawing(page, VisioDrawingOptions.Snapshot(options), default);

    internal static VisioPage WithUnit(this VisioPage page, VisioMeasurementUnit unit) {
        page.DefaultUnit = unit;
        page.ScaleMeasurementUnit = unit;
        return page;
    }
}

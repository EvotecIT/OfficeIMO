namespace OfficeIMO.Visio.Stencils;

public static partial class VisioStencilPageExtensions {
    /// <summary>Adds a stencil shape at its default size, placed by its top-left corner.</summary>
    /// <param name="page">Page that receives the shape.</param>
    /// <param name="stencil">Stencil shape to add.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; the next free id when omitted.</param>
    public static VisioShape AddStencilShape(this VisioPage page, VisioStencilShape stencil, OfficeLength left, OfficeLength top, string? text = null, string? id = null) {
        ArgumentNullException.ThrowIfNull(page);
        return PlaceTopLeft(page, page.AddStencilShapeAtPin(stencil, id ?? page.NextId(), OfficeLength.Zero, OfficeLength.Zero, text), left, top);
    }

    /// <summary>Adds a stencil shape with an explicit size, placed by its top-left corner.</summary>
    /// <param name="page">Page that receives the shape.</param>
    /// <param name="stencil">Stencil shape to add.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; the next free id when omitted.</param>
    public static VisioShape AddStencilShape(this VisioPage page, VisioStencilShape stencil, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) {
        ArgumentNullException.ThrowIfNull(page);
        return PlaceTopLeft(page, page.AddStencilShapeAtPin(stencil, id ?? page.NextId(), OfficeLength.Zero, OfficeLength.Zero, width, height, text), left, top);
    }

    /// <summary>Adds a shape from a stencil catalog at its default size, placed by its top-left corner.</summary>
    /// <param name="page">Page that receives the shape.</param>
    /// <param name="catalog">Catalog that holds the stencil.</param>
    /// <param name="stencilIdOrName">Stencil id or name in the catalog.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; the next free id when omitted.</param>
    public static VisioShape AddStencilShape(this VisioPage page, VisioStencilCatalog catalog, string stencilIdOrName, OfficeLength left, OfficeLength top, string? text = null, string? id = null) {
        ArgumentNullException.ThrowIfNull(page);
        return PlaceTopLeft(page, page.AddStencilShapeAtPin(catalog, stencilIdOrName, id ?? page.NextId(), OfficeLength.Zero, OfficeLength.Zero, text), left, top);
    }

    /// <summary>Adds a shape from a stencil catalog with an explicit size, placed by its top-left corner.</summary>
    /// <param name="page">Page that receives the shape.</param>
    /// <param name="catalog">Catalog that holds the stencil.</param>
    /// <param name="stencilIdOrName">Stencil id or name in the catalog.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; the next free id when omitted.</param>
    public static VisioShape AddStencilShape(this VisioPage page, VisioStencilCatalog catalog, string stencilIdOrName, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) {
        ArgumentNullException.ThrowIfNull(page);
        return PlaceTopLeft(page, page.AddStencilShapeAtPin(catalog, stencilIdOrName, id ?? page.NextId(), OfficeLength.Zero, OfficeLength.Zero, width, height, text), left, top);
    }

    /// <summary>Adds a shape from the built-in stencils at its default size, placed by its top-left corner.</summary>
    /// <param name="page">Page that receives the shape.</param>
    /// <param name="stencilIdOrName">Built-in stencil id or name.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; the next free id when omitted.</param>
    public static VisioShape AddStencilShape(this VisioPage page, string stencilIdOrName, OfficeLength left, OfficeLength top, string? text = null, string? id = null) {
        ArgumentNullException.ThrowIfNull(page);
        return PlaceTopLeft(page, page.AddStencilShapeAtPin(stencilIdOrName, id ?? page.NextId(), OfficeLength.Zero, OfficeLength.Zero, text), left, top);
    }

    /// <summary>Adds a shape from the built-in stencils with an explicit size, placed by its top-left corner.</summary>
    /// <param name="page">Page that receives the shape.</param>
    /// <param name="stencilIdOrName">Built-in stencil id or name.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; the next free id when omitted.</param>
    public static VisioShape AddStencilShape(this VisioPage page, string stencilIdOrName, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) {
        ArgumentNullException.ThrowIfNull(page);
        return PlaceTopLeft(page, page.AddStencilShapeAtPin(stencilIdOrName, id ?? page.NextId(), OfficeLength.Zero, OfficeLength.Zero, width, height, text), left, top);
    }

    private static VisioShape PlaceTopLeft(VisioPage page, VisioShape shape, OfficeLength left, OfficeLength top) {
        shape.PinXInches = left.ToInches() + shape.LocPinXInches;
        shape.PinYInches = page.HeightInches - top.ToInches() - (shape.HeightInches - shape.LocPinYInches);
        return shape;
    }

    // Centre-placed forms with the id first, used by the diagram builders and tests.
    internal static VisioShape AddStencilShapeAtPin(this VisioPage page, VisioStencilShape stencil, string id, OfficeLength x, OfficeLength y, string? text = null) {
        ArgumentNullException.ThrowIfNull(page);
        return AddStencilShapeInches(page, stencil, id, VisioMeasurementUnitExtensions.FromInches(x.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(y.ToInches(), page.DefaultUnit), text);
    }

    // Centre-placed forms with the id first, used by the diagram builders and tests.
    internal static VisioShape AddStencilShapeAtPin(this VisioPage page, VisioStencilShape stencil, string id, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height, string? text = null) {
        ArgumentNullException.ThrowIfNull(page);
        return AddStencilShapeInches(page, stencil, id, VisioMeasurementUnitExtensions.FromInches(x.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(y.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(width.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(height.ToInches(), page.DefaultUnit), text);
    }

    // Centre-placed forms with the id first, used by the diagram builders and tests.
    internal static VisioShape AddStencilShapeAtPin(this VisioPage page, VisioStencilCatalog catalog, string stencilIdOrName, string id, OfficeLength x, OfficeLength y, string? text = null) {
        ArgumentNullException.ThrowIfNull(page);
        return AddStencilShapeInches(page, catalog, stencilIdOrName, id, VisioMeasurementUnitExtensions.FromInches(x.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(y.ToInches(), page.DefaultUnit), text);
    }

    // Centre-placed forms with the id first, used by the diagram builders and tests.
    internal static VisioShape AddStencilShapeAtPin(this VisioPage page, VisioStencilCatalog catalog, string stencilIdOrName, string id, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height, string? text = null) {
        ArgumentNullException.ThrowIfNull(page);
        return AddStencilShapeInches(page, catalog, stencilIdOrName, id, VisioMeasurementUnitExtensions.FromInches(x.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(y.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(width.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(height.ToInches(), page.DefaultUnit), text);
    }

    // Centre-placed forms with the id first, used by the diagram builders and tests.
    internal static VisioShape AddStencilShapeAtPin(this VisioPage page, string stencilIdOrName, string id, OfficeLength x, OfficeLength y, string? text = null) {
        ArgumentNullException.ThrowIfNull(page);
        return AddStencilShapeInches(page, stencilIdOrName, id, VisioMeasurementUnitExtensions.FromInches(x.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(y.ToInches(), page.DefaultUnit), text);
    }

    // Centre-placed forms with the id first, used by the diagram builders and tests.
    internal static VisioShape AddStencilShapeAtPin(this VisioPage page, string stencilIdOrName, string id, OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height, string? text = null) {
        ArgumentNullException.ThrowIfNull(page);
        return AddStencilShapeInches(page, stencilIdOrName, id, VisioMeasurementUnitExtensions.FromInches(x.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(y.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(width.ToInches(), page.DefaultUnit), VisioMeasurementUnitExtensions.FromInches(height.ToInches(), page.DefaultUnit), text);
    }
}

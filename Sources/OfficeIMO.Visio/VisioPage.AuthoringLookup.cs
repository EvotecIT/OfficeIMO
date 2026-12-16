namespace OfficeIMO.Visio;

public partial class VisioPage {
    /// <summary>Gets a shape on the page by identifier, including shapes nested inside groups, or null when there is none.</summary>
    /// <param name="id">Shape identifier.</param>
    public VisioShape? GetShape(string id) {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        foreach (VisioShape shape in Shapes) {
            VisioShape? result = shape.FindDescendantById(id);
            if (result != null) return result;
        }

        return null;
    }

    /// <summary>Gets a shape by identifier, throwing when the page has none.</summary>
    internal VisioShape RequireShape(string id) => GetShape(id) ?? throw new ArgumentException($"Unknown shape id '{id}'.", nameof(id));
}

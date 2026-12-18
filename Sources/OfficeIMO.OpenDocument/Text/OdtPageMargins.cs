namespace OfficeIMO.OpenDocument;

/// <summary>The page margins of an ODT page layout. Changes apply to the layout they came from.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtPageMargins {
    private readonly OdtPageLayout _layout;

    internal OdtPageMargins(OdtPageLayout layout) {
        _layout = layout;
    }

    /// <summary>Top page margin.</summary>
    public OfficeLength Top { get => _layout.MarginTop; set => _layout.MarginTop = value; }

    /// <summary>Bottom page margin.</summary>
    public OfficeLength Bottom { get => _layout.MarginBottom; set => _layout.MarginBottom = value; }

    /// <summary>Left page margin.</summary>
    public OfficeLength Left { get => _layout.MarginLeft; set => _layout.MarginLeft = value; }

    /// <summary>Right page margin.</summary>
    public OfficeLength Right { get => _layout.MarginRight; set => _layout.MarginRight = value; }
}

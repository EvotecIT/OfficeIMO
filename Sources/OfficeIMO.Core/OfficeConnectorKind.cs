namespace OfficeIMO.Drawing;

/// <summary>The path a connector line takes between the shapes it joins.</summary>
public enum OfficeConnectorKind {
    /// <summary>One straight segment.</summary>
    Straight,
    /// <summary>Horizontal and vertical segments joined at right angles.</summary>
    Elbow,
    /// <summary>A smooth curve.</summary>
    Curved
}

namespace OfficeIMO.OpenDocument;

/// <summary>Projection bounds in points, kept at full precision instead of rounding to EMUs.</summary>
internal readonly record struct OdfPointBounds(double Left, double Top, double Width, double Height);

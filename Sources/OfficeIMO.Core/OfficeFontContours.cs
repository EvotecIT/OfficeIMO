namespace OfficeIMO.Drawing;

/// <summary>Bridges the read-only contour lists font programs return to the renderers that adjust them in place.</summary>
internal static class OfficeFontContours {
    /// <summary>Returns the contours as mutable lists, reusing them when the font program already built mutable lists.</summary>
    internal static List<List<OfficePoint>> Mutable(IReadOnlyList<IReadOnlyList<OfficePoint>> contours) {
        if (contours is List<List<OfficePoint>> mutable) return mutable;
        var copy = new List<List<OfficePoint>>(contours.Count);
        foreach (IReadOnlyList<OfficePoint> contour in contours) copy.Add(new List<OfficePoint>(contour));
        return copy;
    }
}

namespace OfficeIMO.Drawing;

/// <summary>
/// Point lists kept per thread for outlines that are painted once and dropped, such as the glyphs of a text run.
/// Whoever built the outline may release it after painting; an outline that is kept is simply not released.
/// </summary>
internal static class OfficeContourPool {
    // Stroke outlines are many pieces of a few points, glyph contours fewer lists of dozens of points. Keeping them
    // apart stops a glyph contour from growing a list that was sized for a stroke piece.
    private const int SmallCapacity = 8;
    private const int MaximumCapacity = 1024;
    private const int MaximumSmallLists = 4096;
    private const int MaximumLargePoints = 16384;

    [ThreadStatic] private static Stack<List<OfficePoint>>? t_small;
    [ThreadStatic] private static Stack<List<OfficePoint>>? t_large;
    [ThreadStatic] private static int t_largePoints;

    /// <summary>Returns an empty list that holds <paramref name="capacity"/> points, usually without allocating.</summary>
    internal static List<OfficePoint> Rent(int capacity) {
        if (capacity <= SmallCapacity) return t_small is { Count: > 0 } small ? small.Pop() : new List<OfficePoint>(capacity);
        if (t_large is not { Count: > 0 } large) return new List<OfficePoint>(capacity);
        List<OfficePoint> list = large.Pop();
        t_largePoints -= list.Capacity;
        if (list.Capacity < capacity) list.Capacity = capacity;
        return list;
    }

    /// <summary>Takes a list back. The caller must hold the only reference and must not use it again.</summary>
    internal static void Release(List<OfficePoint> list) {
        int capacity = list.Capacity;
        if (capacity == 0 || capacity > MaximumCapacity) return;
        list.Clear();
        if (capacity <= SmallCapacity) {
            Stack<List<OfficePoint>> small = t_small ??= new Stack<List<OfficePoint>>();
            if (small.Count < MaximumSmallLists) small.Push(list);
        } else if (t_largePoints + capacity <= MaximumLargePoints) {
            (t_large ??= new Stack<List<OfficePoint>>()).Push(list);
            t_largePoints += capacity;
        }
    }

    /// <summary>Takes back every list of an outline, each of which must be referenced from that outline only.</summary>
    internal static void Release(List<List<OfficePoint>> outline) {
        for (int index = outline.Count - 1; index >= 0; index--) Release(outline[index]);
        outline.Clear();
    }
}

namespace OfficeIMO.Drawing;

/// <summary>Follows the way Office changes the color of a gradient between two colors.</summary>
internal static class OfficeGradientEasing {
    // The color differs by at most two of 255 levels from the curve between these steps.
    private const int Steps = 32;

    /// <summary>
    /// Adds the stops that make a gradient between two colors start and end slowly and mix its colors by their light.
    /// PowerPoint does this for a gradient from one end to the other, also when it returns to its first color, as long as
    /// both colors are opaque. All other stops change the color evenly and are returned as they are.
    /// </summary>
    /// <param name="stops">Stops in the order of their offsets.</param>
    internal static IReadOnlyList<OfficeGradientStop> Apply(IReadOnlyList<OfficeGradientStop> stops) {
        // Of several stops at the start, only the last one shows.
        int first = 0;
        while (first + 1 < stops.Count && stops[first + 1].Offset <= 0D) first++;
        int count = stops.Count - first, last = stops.Count - 1;
        if (count is not (2 or 3) || stops[first].Offset > 0D || stops[last].Offset < 1D) return stops;
        if (count == 3 && (stops[first].Color != stops[last].Color || stops[first + 1].Offset >= 1D)) return stops;
        for (int index = first; index <= last; index++) if (stops[index].Color.A != 255) return stops;

        var eased = new List<OfficeGradientStop> { stops[first] };
        for (int index = first + 1; index <= last; index++) {
            OfficeGradientStop from = stops[index - 1], to = stops[index];
            if (from.Color != to.Color) {
                for (int step = 1; step < Steps; step++) {
                    double position = (double)step / Steps;
                    eased.Add(new OfficeGradientStop(from.Offset + (to.Offset - from.Offset) * position,
                        OfficeColorSpaceConverter.MixLight(from.Color, to.Color, (1D - Math.Cos(Math.PI * position)) / 2D)));
                }
            }
            eased.Add(to);
        }
        return eased;
    }
}

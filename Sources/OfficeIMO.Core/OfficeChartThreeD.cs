using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>The solid that a 3-D bar is drawn as. Solids that end at the maximum narrow towards the highest value of the axis.</summary>
internal enum OfficeChartSolid { Box, Cylinder, Cone, ConeToMaximum, Pyramid, PyramidToMaximum }

/// <summary>The view of a 3-D chart as its file stores it.</summary>
internal sealed record OfficeChartThreeD {
    /// <summary>The elevation in degrees; positive values look from above.</summary>
    internal double Elevation { get; init; }

    /// <summary>The turn about the vertical axis in degrees, from 0 to 360.</summary>
    internal double Rotation { get; init; }

    /// <summary>The stored perspective; 0 draws parallel lines as parallel.</summary>
    internal double Perspective { get; init; }

    /// <summary>Whether the front stays square to the page and only the depth is drawn at an angle.</summary>
    internal bool RightAngles { get; init; }

    /// <summary>The height of the plot as a share of its width; null follows the chart.</summary>
    internal double? HeightPercent { get; init; }

    internal double DepthPercent { get; init; } = 100D;

    internal double GapDepthPercent { get; init; } = 150D;

    /// <summary>Whether the series stand behind each other.</summary>
    internal bool SeriesAlongDepth { get; init; }

    internal OfficeChartSeriesAxis? SeriesAxis { get; init; }

    internal OfficeChartPointStyle? BackWall { get; init; }

    internal OfficeChartPointStyle? SideWall { get; init; }

    internal OfficeChartPointStyle? Floor { get; init; }

    /// <summary>How thick the walls and the floor are as shares of the height of the plot; they grow outwards.</summary>
    internal double BackWallThickness { get; init; }
    internal double SideWallThickness { get; init; }
    internal double FloorThickness { get; init; }

    internal OfficeChartSurface? Surface { get; init; }
}

/// <summary>The axis that names the series along the depth of a 3-D chart.</summary>
internal sealed record OfficeChartSeriesAxis(bool ShowLabels, OfficeChartPointStyle? Line, OfficeChartPointStyle? GridLines, bool Reversed) {
    internal string? Title { get; init; }

    /// <summary>Whether the title reads from bottom to top.</summary>
    internal bool TitleUpright { get; init; }
}

/// <summary>The bands of a surface chart.</summary>
/// <param name="Wireframe">Whether only the edges are drawn, in the colours of the bands.</param>
/// <param name="AutomaticColors">The automatic colours of the bands by the number of bands.</param>
/// <param name="Bands">The stored formatting of single bands.</param>
/// <param name="HiddenLegendEntries">The bands whose legend entries are deleted.</param>
internal sealed record OfficeChartSurface(bool Wireframe, IReadOnlyList<IReadOnlyList<OfficeColor>> AutomaticColors,
    IReadOnlyDictionary<int, OfficeChartPointStyle>? Bands, IReadOnlyCollection<int>? HiddenLegendEntries = null);

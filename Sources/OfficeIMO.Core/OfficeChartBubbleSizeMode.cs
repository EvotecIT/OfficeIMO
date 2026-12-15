using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Defines how bubble values are translated into rendered bubble dimensions.
/// </summary>
public enum OfficeChartBubbleSizeMode {
    /// <summary>
    /// Bubble values are proportional to the rendered bubble area.
    /// </summary>
    Area,

    /// <summary>
    /// Bubble values are proportional to the rendered bubble width.
    /// </summary>
    Width
}

using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>The route a worksheet connector takes between its ends.</summary>
    public enum ExcelConnectorKind {
        /// <summary>A straight line (<c>straightConnector1</c>).</summary>
        Straight,
        /// <summary>Horizontal and vertical segments with right-angle bends (<c>bentConnector</c> presets).</summary>
        Elbow,
        /// <summary>A smooth curve (<c>curvedConnector</c> presets).</summary>
        Curved
    }

    /// <summary>Controls the route, line and ends of a worksheet connector.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelConnectorOptions {
        /// <summary>Gets or sets the route. Defaults to a straight line.</summary>
        public ExcelConnectorKind Kind { get; set; } = ExcelConnectorKind.Straight;
        /// <summary>Gets or sets the drawing name used by Excel's selection pane.</summary>
        public string? Name { get; set; }
        /// <summary>Gets or sets the alternative text description.</summary>
        public string? Description { get; set; }
        /// <summary>Gets or sets the line color; null uses the theme's accent color, as Excel draws a new connector.</summary>
        public OfficeColor? LineColor { get; set; }
        /// <summary>Gets or sets the line width. Defaults to 0.75 points.</summary>
        public OfficeLength LineWidth { get; set; } = OfficeLength.Points(0.75);
        /// <summary>Gets or sets the line dash pattern.</summary>
        public OfficeStrokeDashStyle DashStyle { get; set; } = OfficeStrokeDashStyle.Solid;
        /// <summary>Gets or sets the arrowhead at the start of the connector.</summary>
        public OfficeLineMarkerKind StartArrow { get; set; } = OfficeLineMarkerKind.None;
        /// <summary>Gets or sets the arrowhead at the end of the connector.</summary>
        public OfficeLineMarkerKind EndArrow { get; set; } = OfficeLineMarkerKind.None;
        /// <summary>
        /// Gets or sets the connection site on the start shape, as Excel numbers them from zero: for rectangles and
        /// rounded rectangles 0 top, 1 left, 2 bottom, 3 right; for ellipses 0 top and counterclockwise in eighths
        /// (2 left, 4 bottom, 6 right). Null picks the side facing the other shape. Ignored between points.
        /// </summary>
        public int? StartConnectionSite { get; set; }
        /// <summary>Gets or sets the connection site on the end shape; see <see cref="StartConnectionSite"/>.</summary>
        public int? EndConnectionSite { get; set; }

        internal ExcelConnectorOptions Snapshot() => (ExcelConnectorOptions)MemberwiseClone();
    }
}

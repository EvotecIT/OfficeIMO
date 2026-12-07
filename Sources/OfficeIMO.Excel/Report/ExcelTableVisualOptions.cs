using SixColor = OfficeIMO.OfficeColor;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Options for conditional-formatting icon sets applied to a column.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelIconSetOptions {
        /// <summary>Icon set type (e.g., ThreeTrafficLights1).</summary>
        public ExcelIconSet IconSet { get; set; } = ExcelIconSet.ThreeTrafficLights1;
        /// <summary>Whether to show the cell’s value alongside icons.</summary>
        public bool ShowValue { get; set; } = true;
        /// <summary>Reverse the icon order.</summary>
        public bool ReverseOrder { get; set; } = false;
        /// <summary>Optional explicit percent thresholds (0..100). Length must match icon count (3/4/5).</summary>
        public double[]? PercentThresholds { get; set; }
        /// <summary>Optional explicit numeric thresholds. Length must match icon count (3/4/5).</summary>
        public double[]? NumberThresholds { get; set; }
    }
    /// <summary>
    /// Declarative visual options for tables produced by ExcelReportBuilder.AddTable.
    /// Keeps the API generic so callers can style by header names without project-specific code.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelTableVisualOptions {
        /// <summary>Freeze through the header row for easier scrolling.</summary>
        public bool FreezeHeaderRow { get; set; } = true;

        /// <summary>Emphasize the first table column when the selected table style supports it.</summary>
        public bool ShowFirstColumn { get; set; }

        /// <summary>Emphasize the last table column when the selected table style supports it.</summary>
        public bool ShowLastColumn { get; set; }

        /// <summary>Show alternating row stripes for the table.</summary>
        public bool ShowRowStripes { get; set; } = true;

        /// <summary>Show alternating column stripes for the table.</summary>
        public bool ShowColumnStripes { get; set; }

        /// <summary>
        /// Apply a numeric format with fixed decimals by header name.
        /// </summary>
        public IDictionary<string, int> NumericColumnDecimals { get; } = new Dictionary<string, int>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Apply a custom number format pattern by header name.
        /// </summary>
        public IDictionary<string, string> NumericColumnFormats { get; } = new Dictionary<string, string>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Add a data bar to a column with a specific color by header name.
        /// </summary>
        public IDictionary<string, SixColor> DataBars { get; } = new Dictionary<string, SixColor>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Add an icon set to columns identified by header name (simple).
        /// </summary>
        public ISet<string> IconSetColumns { get; } = new HashSet<string>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Detailed icon set options by header name.
        /// </summary>
        public IDictionary<string, ExcelIconSetOptions> IconSets { get; } = new Dictionary<string, ExcelIconSetOptions>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Apply background colors depending on cell text for a given header name.
        /// </summary>
        public IDictionary<string, IDictionary<string, OfficeColor>> TextBackgrounds { get; } = new Dictionary<string, IDictionary<string, OfficeColor>>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Makes cells bold when their text matches any value in the set, keyed by header name.
        /// </summary>
        public IDictionary<string, ISet<string>> BoldByText { get; } = new Dictionary<string, ISet<string>>(System.StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// When true, applies generic numeric formatting and a subtle data bar to columns
        /// that originate from mapped collections (heuristic: path contains a '.').
        /// </summary>
        public bool AutoFormatDynamicCollections { get; set; } = true;

        /// <summary>
        /// Optional override for the data bar color used by AutoFormatDynamicCollections.
        /// </summary>
        public SixColor AutoFormatDataBarColor { get; set; } = SixColor.LightSkyBlue;

        /// <summary>
        /// Optional override for decimals used by AutoFormatDynamicCollections.
        /// </summary>
        public int AutoFormatDecimals { get; set; } = 2;
    }
}

using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    /// <summary>Explicit paper size and printable margins of a report page.</summary>
    public sealed class AccessReportPageSettings {
        /// <summary>Describes a page without consulting printer or operating system settings.</summary>
        public AccessReportPageSettings(OfficePageSize pageSize, OfficeLength leftMargin, OfficeLength topMargin,
            OfficeLength rightMargin, OfficeLength bottomMargin, AccessReportColumns? columns = null)
            : this(AccessTwips.Positive(pageSize.Width, nameof(pageSize)), AccessTwips.Positive(pageSize.Height, nameof(pageSize)),
                AccessTwips.From(leftMargin, nameof(leftMargin)), AccessTwips.From(topMargin, nameof(topMargin)),
                AccessTwips.From(rightMargin, nameof(rightMargin)), AccessTwips.From(bottomMargin, nameof(bottomMargin)), columns) { }

        /// <summary>Describes a page with equal margins on all sides.</summary>
        public AccessReportPageSettings(OfficePageSize pageSize, OfficeLength margin, AccessReportColumns? columns = null)
            : this(pageSize, margin, margin, margin, margin, columns) { }

        internal AccessReportPageSettings(int width, int height, int leftMargin, int topMargin, int rightMargin, int bottomMargin,
            AccessReportColumns? columns = null) {
            if (width <= 0) throw new ArgumentOutOfRangeException(nameof(width));
            if (height <= 0) throw new ArgumentOutOfRangeException(nameof(height));
            if (leftMargin < 0 || leftMargin >= width) throw new ArgumentOutOfRangeException(nameof(leftMargin));
            if (topMargin < 0 || topMargin >= height) throw new ArgumentOutOfRangeException(nameof(topMargin));
            if (rightMargin < 0 || rightMargin >= width - leftMargin) throw new ArgumentOutOfRangeException(nameof(rightMargin));
            if (bottomMargin < 0 || bottomMargin >= height - topMargin) throw new ArgumentOutOfRangeException(nameof(bottomMargin));
            WidthTwips = width;
            HeightTwips = height;
            LeftMarginTwips = leftMargin;
            TopMarginTwips = topMargin;
            RightMarginTwips = rightMargin;
            BottomMarginTwips = bottomMargin;
            Columns = columns;
        }

        internal int WidthTwips { get; }
        internal int HeightTwips { get; }
        internal int LeftMarginTwips { get; }
        internal int TopMarginTwips { get; }
        internal int RightMarginTwips { get; }
        internal int BottomMarginTwips { get; }

        /// <summary>Paper size including margins.</summary>
        public OfficePageSize PageSize => new(AccessTwips.Length(WidthTwips), AccessTwips.Length(HeightTwips));
        /// <summary>Distance to the left edge of the report.</summary>
        public OfficeLength LeftMargin => AccessTwips.Length(LeftMarginTwips);
        /// <summary>Space above the first section.</summary>
        public OfficeLength TopMargin => AccessTwips.Length(TopMarginTwips);
        /// <summary>Minimum space to the right of the report.</summary>
        public OfficeLength RightMargin => AccessTwips.Length(RightMarginTwips);
        /// <summary>Space below the printable area.</summary>
        public OfficeLength BottomMargin => AccessTwips.Length(BottomMarginTwips);
        /// <summary>Detail grid, or null for ordinary single-column pagination.</summary>
        public AccessReportColumns? Columns { get; }
    }

    /// <summary>One evaluated section positioned on a report page.</summary>
    public sealed class AccessReportPlacement {
        internal AccessReportPlacement(AccessReportSection section, int left, int top, int height) {
            Content = section;
            LeftTwips = left;
            TopTwips = top;
            HeightTwips = height;
        }

        /// <summary>Evaluated controls with coordinates relative to the section.</summary>
        public AccessReportSection Content { get; }
        internal int LeftTwips { get; }
        internal int TopTwips { get; }
        internal int HeightTwips { get; }
        /// <summary>Distance from the paper left edge, including the margin and column offset.</summary>
        public OfficeLength Left => AccessTwips.Length(LeftTwips);
        /// <summary>Distance from the paper top.</summary>
        public OfficeLength Top => AccessTwips.Length(TopTwips);
        /// <summary>Height placed on this page, excluding any trailing blank space carried to the next page.</summary>
        public OfficeLength Height => AccessTwips.Length(HeightTwips);
    }

    /// <summary>A fixed-height report page with all sections in print order.</summary>
    public sealed partial class AccessReportPage {
        private readonly CultureInfo _culture;
        internal AccessReportPage(int number, AccessReportPageSettings settings, CultureInfo culture, List<AccessReportPlacement> sections,
            OfficeFontInfo? defaultFont = null, OfficeColor? textColor = null) {
            DefaultFont = defaultFont ?? new OfficeFontInfo("Arial", 8);
            _textColor = textColor ?? OfficeColor.FromRgb(0, 0, 0);
            _culture = culture;
            Number = number;
            Settings = settings;
            Sections = sections.AsReadOnly();
        }

        private readonly OfficeColor _textColor;

        /// <summary>Default face and size for this page, including the desktop label template when present.</summary>
        public OfficeFontInfo DefaultFont { get; }

        /// <summary>One-based page number.</summary>
        public int Number { get; }
        /// <summary>Page geometry.</summary>
        public AccessReportPageSettings Settings { get; }
        /// <summary>Sections including any repeated page header and footer.</summary>
        public IReadOnlyList<AccessReportPlacement> Sections { get; }
    }
}

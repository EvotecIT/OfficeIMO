using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    /// <summary>Explicit paper dimensions and printable margins in twips (1,440 per inch).</summary>
    public sealed class AccessReportPageSettings {
        /// <summary>Describe a page without consulting printer or operating system settings.</summary>
        public AccessReportPageSettings(int width, int height, int leftMargin, int topMargin, int rightMargin, int bottomMargin,
            AccessReportColumns? columns = null) {
            if (width <= 0) throw new ArgumentOutOfRangeException(nameof(width));
            if (height <= 0) throw new ArgumentOutOfRangeException(nameof(height));
            if (leftMargin < 0 || leftMargin >= width) throw new ArgumentOutOfRangeException(nameof(leftMargin));
            if (topMargin < 0 || topMargin >= height) throw new ArgumentOutOfRangeException(nameof(topMargin));
            if (rightMargin < 0 || rightMargin >= width - leftMargin) throw new ArgumentOutOfRangeException(nameof(rightMargin));
            if (bottomMargin < 0 || bottomMargin >= height - topMargin) throw new ArgumentOutOfRangeException(nameof(bottomMargin));
            Width = width;
            Height = height;
            LeftMargin = leftMargin;
            TopMargin = topMargin;
            RightMargin = rightMargin;
            BottomMargin = bottomMargin;
            Columns = columns;
        }

        /// <summary>Paper width including margins.</summary>
        public int Width { get; }
        /// <summary>Paper height including margins.</summary>
        public int Height { get; }
        /// <summary>Distance to the left edge of the report.</summary>
        public int LeftMargin { get; }
        /// <summary>Space above the first section.</summary>
        public int TopMargin { get; }
        /// <summary>Minimum space to the right of the report.</summary>
        public int RightMargin { get; }
        /// <summary>Space below the printable area.</summary>
        public int BottomMargin { get; }
        /// <summary>Detail grid, or null for ordinary single-column pagination.</summary>
        public AccessReportColumns? Columns { get; }
    }

    /// <summary>One evaluated section positioned on a report page.</summary>
    public sealed class AccessReportPlacement {
        internal AccessReportPlacement(AccessReportSection section, int left, int top, int height) {
            Content = section;
            Left = left;
            Top = top;
            Height = height;
        }

        /// <summary>Evaluated controls with coordinates relative to the section.</summary>
        public AccessReportSection Content { get; }
        /// <summary>Distance from the paper left edge in twips, including the margin and column offset.</summary>
        public int Left { get; }
        /// <summary>Distance from the paper top in twips.</summary>
        public int Top { get; }
        /// <summary>Height placed on this page, excluding any trailing blank space carried to the next page.</summary>
        public int Height { get; }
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
        /// <summary>Page geometry in twips.</summary>
        public AccessReportPageSettings Settings { get; }
        /// <summary>Sections including any repeated page header and footer.</summary>
        public IReadOnlyList<AccessReportPlacement> Sections { get; }
    }
}

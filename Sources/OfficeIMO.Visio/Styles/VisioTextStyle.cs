using System.Xml.Linq;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Reusable text style for the full text block of a Visio shape.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioTextStyle {
        private OfficeTextDecorationStyle? _underlineStyle;
        private OfficeTextDecorationStyle? _strikethroughStyle;
        private VisioTextCapitalization? _capitalization;
        private OfficeTextBaseline? _baseline;
        private string? _fontFamily;
        /// <summary>Font family name, such as Aptos or Calibri.</summary>
        public string? FontFamily {
            get => _fontFamily;
            set { _fontFamily = value; FontFamilyAssigned = true; }
        }
        internal bool FontFamilyAssigned { get; set; }

        /// <summary>Text color.</summary>
        public Color? Color { get => _color; set => _color = value?.Resolve(OfficeTheme.Default); }
        private Color? _color;

        /// <summary>Font size.</summary>
        public OfficeLength? FontSize {
            get => FontSizePoints is { } points ? OfficeLength.Points(points) : null;
            set => FontSizePoints = value?.ToPoints();
        }

        internal double? FontSizePoints { get; set; }

        /// <summary>Whether text is bold.</summary>
        public bool? Bold { get; set; }

        /// <summary>Whether text is italic.</summary>
        public bool? Italic { get; set; }

        /// <summary>Whether text is underlined. Enabling preserves a selected pattern.</summary>
        public bool? Underline {
            get => _underlineStyle.HasValue ? _underlineStyle.Value != OfficeTextDecorationStyle.None : (bool?)null;
            set {
                if (value != true || Underline != true)
                    UnderlineStyle = value.HasValue
                        ? value.Value ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None
                        : (OfficeTextDecorationStyle?)null;
            }
        }

        /// <summary>Native underline variant. Visio supports none, single, and double.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle {
            get => _underlineStyle;
            set {
                ValidateNativeDecoration(value, nameof(UnderlineStyle));
                _underlineStyle = value;
            }
        }

        /// <summary>Whether text has strikethrough. Enabling preserves a selected pattern.</summary>
        public bool? Strikethrough {
            get => _strikethroughStyle.HasValue ? _strikethroughStyle.Value != OfficeTextDecorationStyle.None : (bool?)null;
            set {
                if (value != true || Strikethrough != true)
                    StrikethroughStyle = value.HasValue
                        ? value.Value ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None
                        : (OfficeTextDecorationStyle?)null;
            }
        }

        /// <summary>Native strikethrough variant. Visio supports none, single, and double.</summary>
        public OfficeTextDecorationStyle? StrikethroughStyle {
            get => _strikethroughStyle;
            set {
                ValidateNativeDecoration(value, nameof(StrikethroughStyle));
                _strikethroughStyle = value;
            }
        }

        /// <summary>Whether Visio's native small-capital style bit is active.</summary>
        public bool? SmallCaps { get; set; }

        /// <summary>Native display-time capitalization mode.</summary>
        public VisioTextCapitalization? Capitalization {
            get => _capitalization;
            set {
                if (value.HasValue && (value.Value < VisioTextCapitalization.Normal || value.Value > VisioTextCapitalization.InitialCaps)) throw new ArgumentOutOfRangeException(nameof(Capitalization));
                _capitalization = value;
            }
        }

        /// <summary>Native baseline placement.</summary>
        public OfficeTextBaseline? Baseline {
            get => _baseline;
            set {
                if (value.HasValue && (value.Value < OfficeTextBaseline.Normal || value.Value > OfficeTextBaseline.Subscript)) throw new ArgumentOutOfRangeException(nameof(Baseline));
                _baseline = value;
            }
        }

        /// <summary>Horizontal text alignment.</summary>
        public OfficeAlignment? HorizontalAlignment { get; set; }

        /// <summary>Vertical text alignment.</summary>
        public OfficeTextVerticalAlignment? VerticalAlignment { get; set; }

        /// <summary>Left text margin.</summary>
        public OfficeLength? LeftMargin { get => LeftMarginInches.HasValue ? OfficeLength.Inches(LeftMarginInches.Value) : (OfficeLength?)null; set => LeftMarginInches = value?.ToInches(); }

        internal double? LeftMarginInches { get; set; }

        /// <summary>Right text margin.</summary>
        public OfficeLength? RightMargin { get => RightMarginInches.HasValue ? OfficeLength.Inches(RightMarginInches.Value) : (OfficeLength?)null; set => RightMarginInches = value?.ToInches(); }

        internal double? RightMarginInches { get; set; }

        /// <summary>Top text margin.</summary>
        public OfficeLength? TopMargin { get => TopMarginInches.HasValue ? OfficeLength.Inches(TopMarginInches.Value) : (OfficeLength?)null; set => TopMarginInches = value?.ToInches(); }

        internal double? TopMarginInches { get; set; }

        /// <summary>Bottom text margin.</summary>
        public OfficeLength? BottomMargin { get => BottomMarginInches.HasValue ? OfficeLength.Inches(BottomMarginInches.Value) : (OfficeLength?)null; set => BottomMarginInches = value?.ToInches(); }

        internal double? BottomMarginInches { get; set; }

        /// <summary>Text block pin X relative to the shape origin.</summary>
        public OfficeLength? TextPinX { get => TextPinXInches.HasValue ? OfficeLength.Inches(TextPinXInches.Value) : (OfficeLength?)null; set => TextPinXInches = value?.ToInches(); }

        internal double? TextPinXInches { get; set; }

        /// <summary>Text block pin Y relative to the shape origin.</summary>
        public OfficeLength? TextPinY { get => TextPinYInches.HasValue ? OfficeLength.Inches(TextPinYInches.Value) : (OfficeLength?)null; set => TextPinYInches = value?.ToInches(); }

        internal double? TextPinYInches { get; set; }

        /// <summary>Text block width.</summary>
        public OfficeLength? TextWidth { get => TextWidthInches.HasValue ? OfficeLength.Inches(TextWidthInches.Value) : (OfficeLength?)null; set => TextWidthInches = value?.ToInches(); }

        internal double? TextWidthInches { get; set; }

        /// <summary>Text block height.</summary>
        public OfficeLength? TextHeight { get => TextHeightInches.HasValue ? OfficeLength.Inches(TextHeightInches.Value) : (OfficeLength?)null; set => TextHeightInches = value?.ToInches(); }

        internal double? TextHeightInches { get; set; }

        /// <summary>Text block local pin X relative to the text block origin.</summary>
        public OfficeLength? TextLocPinX { get => TextLocPinXInches.HasValue ? OfficeLength.Inches(TextLocPinXInches.Value) : (OfficeLength?)null; set => TextLocPinXInches = value?.ToInches(); }

        internal double? TextLocPinXInches { get; set; }

        /// <summary>Text block local pin Y relative to the text block origin.</summary>
        public OfficeLength? TextLocPinY { get => TextLocPinYInches.HasValue ? OfficeLength.Inches(TextLocPinYInches.Value) : (OfficeLength?)null; set => TextLocPinYInches = value?.ToInches(); }

        internal double? TextLocPinYInches { get; set; }

        /// <summary>Text block rotation angle in radians.</summary>
        public double? TextAngle { get; set; }

        private Color? _backgroundColor;
        private double? _backgroundTransparency;

        /// <summary>Text block background color. A color with zero alpha explicitly disables the background.</summary>
        public Color? BackgroundColor {
            get => _backgroundColor;
            set { _backgroundColor = value?.Resolve(OfficeTheme.Default); NativeBackgroundColorCell = null; BackgroundColorAssigned = true; }
        }

        /// <summary>Text block background transparency as a percentage from 0 (opaque) to 100 (transparent).</summary>
        public double? BackgroundTransparency {
            get => _backgroundTransparency;
            set { _backgroundTransparency = value; NativeBackgroundTransparencyCell = null; BackgroundTransparencyAssigned = true; }
        }

        // Explicit assignments, including the same value, replace native formulas and errors.
        // Loader initialization and detached cloning restore source cells after assigning values.
        internal XElement? NativeBackgroundColorCell { get; set; }
        internal XElement? NativeBackgroundTransparencyCell { get; set; }
        internal bool BackgroundColorAssigned { get; set; }
        internal bool BackgroundTransparencyAssigned { get; set; }

        internal int? FontFaceId { get; set; }

        /// <summary>Creates a detached copy of this text style.</summary>
        public VisioTextStyle Clone() {
            return new VisioTextStyle {
                FontFamily = FontFamily,
                Color = Color,
                FontSizePoints = FontSizePoints,
                Bold = Bold,
                Italic = Italic,
                UnderlineStyle = UnderlineStyle,
                StrikethroughStyle = StrikethroughStyle,
                SmallCaps = SmallCaps,
                Capitalization = Capitalization,
                Baseline = Baseline,
                HorizontalAlignment = HorizontalAlignment,
                VerticalAlignment = VerticalAlignment,
                LeftMarginInches = LeftMarginInches,
                RightMarginInches = RightMarginInches,
                TopMarginInches = TopMarginInches,
                BottomMarginInches = BottomMarginInches,
                TextPinXInches = TextPinXInches,
                TextPinYInches = TextPinYInches,
                TextWidthInches = TextWidthInches,
                TextHeightInches = TextHeightInches,
                TextLocPinXInches = TextLocPinXInches,
                TextLocPinYInches = TextLocPinYInches,
                TextAngle = TextAngle,
                BackgroundColor = BackgroundColor,
                BackgroundTransparency = BackgroundTransparency,
                FontFaceId = FontFaceId,
                FontFamilyAssigned = FontFamilyAssigned,
                NativeBackgroundColorCell = NativeBackgroundColorCell == null ? null : new XElement(NativeBackgroundColorCell),
                NativeBackgroundTransparencyCell = NativeBackgroundTransparencyCell == null ? null : new XElement(NativeBackgroundTransparencyCell),
                BackgroundColorAssigned = BackgroundColorAssigned,
                BackgroundTransparencyAssigned = BackgroundTransparencyAssigned
            };
        }

        /// <summary>Fills unspecified properties from a detached master style.</summary>
        internal void InheritUnsetFrom(VisioTextStyle source, bool inheritCharacter = true, bool inheritParagraph = true) {
            if (inheritCharacter) {
                _fontFamily ??= source.FontFamily;
                Color ??= source.Color;
                FontSizePoints ??= source.FontSizePoints;
                Bold ??= source.Bold;
                Italic ??= source.Italic;
                UnderlineStyle ??= source.UnderlineStyle;
                StrikethroughStyle ??= source.StrikethroughStyle;
                SmallCaps ??= source.SmallCaps;
                Capitalization ??= source.Capitalization;
                Baseline ??= source.Baseline;
                FontFaceId ??= source.FontFaceId;
            }
            if (inheritParagraph) HorizontalAlignment ??= source.HorizontalAlignment;
            VerticalAlignment ??= source.VerticalAlignment;
            LeftMarginInches ??= source.LeftMarginInches;
            RightMarginInches ??= source.RightMarginInches;
            TopMarginInches ??= source.TopMarginInches;
            BottomMarginInches ??= source.BottomMarginInches;
            TextPinXInches ??= source.TextPinXInches;
            TextPinYInches ??= source.TextPinYInches;
            TextWidthInches ??= source.TextWidthInches;
            TextHeightInches ??= source.TextHeightInches;
            TextLocPinXInches ??= source.TextLocPinXInches;
            TextLocPinYInches ??= source.TextLocPinYInches;
            TextAngle ??= source.TextAngle;
            _backgroundColor ??= source.BackgroundColor;
            _backgroundTransparency ??= source.BackgroundTransparency;
        }

        internal void ScaleTextBlock(double x, double y) {
            TextPinXInches *= x; TextPinYInches *= y; TextWidthInches *= x; TextHeightInches *= y;
            TextLocPinXInches *= x; TextLocPinYInches *= y;
        }

        private static void ValidateNativeDecoration(OfficeTextDecorationStyle? style, string propertyName) {
            if (!style.HasValue) return;
            if (style.Value != OfficeTextDecorationStyle.None &&
                 style.Value != OfficeTextDecorationStyle.Single &&
                 style.Value != OfficeTextDecorationStyle.Double) {
                throw new ArgumentOutOfRangeException(propertyName, style, "Visio supports only none, single, and double text decoration lines.");
            }
        }
    }
}

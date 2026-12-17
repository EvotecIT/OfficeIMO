using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Declares a complete cell style based on the workbook's Normal style, without requiring a source cell.
    /// Definitions are copied when a named style or tabular export is created.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelStyleDefinition {
        /// <summary>Displays text in bold.</summary>
        public bool Bold { get; set; }
        /// <summary>Displays text in italics.</summary>
        public bool Italic { get; set; }
        /// <summary>Optional underline treatment.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle { get; set; }
        /// <summary>Optional font family; null keeps the Normal font.</summary>
        public string? FontFamily { get; set; }
        /// <summary>Optional positive physical font size; null keeps the Normal font size.</summary>
        public OfficeLength? FontSize { get; set; }
        /// <summary>Optional font color.</summary>
        public OfficeColor? Color { get; set; }
        /// <summary>
        /// Optional fill colour: the solid fill, or the background behind <see cref="FillPattern"/>.
        /// </summary>
        public OfficeColor? BackgroundColor { get; set; }
        /// <summary>
        /// Optional fill pattern; null or <see cref="ExcelPatternType.Solid"/> fills solidly with <see cref="BackgroundColor"/>.
        /// Other patterns draw <see cref="PatternColor"/> over <see cref="BackgroundColor"/>.
        /// </summary>
        public ExcelPatternType? FillPattern { get; set; }
        /// <summary>Optional colour of the pattern lines and dots; null leaves Excel's automatic pattern colour.</summary>
        public OfficeColor? PatternColor { get; set; }
        /// <summary>Optional left border.</summary>
        public ExcelBorderLine? LeftBorder { get; set; }
        /// <summary>Optional right border.</summary>
        public ExcelBorderLine? RightBorder { get; set; }
        /// <summary>Optional top border.</summary>
        public ExcelBorderLine? TopBorder { get; set; }
        /// <summary>Optional bottom border.</summary>
        public ExcelBorderLine? BottomBorder { get; set; }
        /// <summary>Optional diagonal border, drawn in the directions chosen by <see cref="DiagonalUp"/> and <see cref="DiagonalDown"/>.</summary>
        public ExcelBorderLine? DiagonalBorder { get; set; }
        /// <summary>Draws the diagonal border from bottom-left to top-right.</summary>
        public bool DiagonalUp { get; set; }
        /// <summary>Draws the diagonal border from top-left to bottom-right.</summary>
        public bool DiagonalDown { get; set; }
        /// <summary>Wraps text within the cell.</summary>
        public bool WrapText { get; set; }
        /// <summary>Optional horizontal alignment.</summary>
        public ExcelHorizontalAlignment? HorizontalAlignment { get; set; }
        /// <summary>Optional vertical alignment.</summary>
        public ExcelVerticalAlignment? VerticalAlignment { get; set; }
        /// <summary>Indent level from 0 to 250. A positive indent without a horizontal alignment also aligns text left, as Excel does.</summary>
        public int Indent { get; set; }
        /// <summary>
        /// Whether cells with this style are locked while the worksheet is protected. Excel locks cells by default;
        /// set false for the input cells of a protected sheet.
        /// </summary>
        public bool Locked { get; set; } = true;
        /// <summary>Hides formulas from the formula bar while the worksheet is protected.</summary>
        public bool FormulaHidden { get; set; }
        /// <summary>
        /// Optional Excel number-format code. Null allows tabular writers to select a temporal
        /// format for dates and durations while preserving the other declared properties.
        /// </summary>
        public string? NumberFormat { get; set; }

        internal static string ValidateNamedStyleName(string name) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentNullException(nameof(name));
            string normalizedName = name.Trim();
            if (normalizedName.Length > 255) throw new ArgumentOutOfRangeException(nameof(name));
            try {
                XmlConvert.VerifyXmlChars(normalizedName);
            } catch (XmlException exception) {
                throw new ArgumentException(
                    "Named-style names cannot contain characters that are invalid in XML.",
                    nameof(name),
                    exception);
            }
            return normalizedName;
        }

        // An unchecked copy for options clones; Snapshot checks the values when a writer starts.
        internal ExcelStyleDefinition Copy() => (ExcelStyleDefinition)MemberwiseClone();

        internal ExcelStyleDefinition Snapshot() {
            ValidateEnum(UnderlineStyle, nameof(UnderlineStyle));
            ValidateEnum(HorizontalAlignment, nameof(HorizontalAlignment));
            ValidateEnum(VerticalAlignment, nameof(VerticalAlignment));
            if (FontSize.HasValue && FontSize.Value <= OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(FontSize), "Font size must be positive.");
            }
            ValidateText(FontFamily, nameof(FontFamily));
            ValidateText(NumberFormat, nameof(NumberFormat));
            if (FillPattern is { } pattern) ExcelSheet.ValidateFillPattern(pattern, nameof(FillPattern));
            if (Indent < 0 || Indent > ExcelSheet.MaximumIndent) throw new ArgumentOutOfRangeException(nameof(Indent), "Indent must be between 0 and 250.");
            ValidateBorder(LeftBorder, nameof(LeftBorder));
            ValidateBorder(RightBorder, nameof(RightBorder));
            ValidateBorder(TopBorder, nameof(TopBorder));
            ValidateBorder(BottomBorder, nameof(BottomBorder));
            ValidateBorder(DiagonalBorder, nameof(DiagonalBorder));
            if (DiagonalBorder.HasValue && !DiagonalUp && !DiagonalDown) {
                throw new ArgumentException("A diagonal border needs DiagonalUp, DiagonalDown or both.", nameof(DiagonalBorder));
            }
            return new ExcelStyleDefinition {
                Bold = Bold, Italic = Italic, UnderlineStyle = UnderlineStyle, FontFamily = FontFamily?.Trim(),
                FontSize = FontSize, Color = Color, BackgroundColor = BackgroundColor,
                FillPattern = FillPattern, PatternColor = PatternColor,
                LeftBorder = LeftBorder, RightBorder = RightBorder, TopBorder = TopBorder, BottomBorder = BottomBorder,
                DiagonalBorder = DiagonalBorder, DiagonalUp = DiagonalUp, DiagonalDown = DiagonalDown,
                WrapText = WrapText, HorizontalAlignment = HorizontalAlignment,
                VerticalAlignment = VerticalAlignment, Indent = Indent, Locked = Locked, FormulaHidden = FormulaHidden,
                NumberFormat = NumberFormat
            };
        }

        /// <summary>Whether the definition sets an alignment attribute.</summary>
        internal bool HasAlignment => WrapText || HorizontalAlignment.HasValue || VerticalAlignment.HasValue || Indent != 0;

        /// <summary>Whether the definition differs from Excel's default protection (locked, formula visible).</summary>
        internal bool HasProtection => !Locked || FormulaHidden;

        /// <summary>Whether the definition sets any border.</summary>
        internal bool HasBorder => LeftBorder.HasValue || RightBorder.HasValue || TopBorder.HasValue || BottomBorder.HasValue
            || DiagonalBorder.HasValue;

        /// <summary>Whether the definition sets a fill.</summary>
        internal bool HasFill => BackgroundColor.HasValue || FillPattern is { } pattern && pattern != ExcelPatternType.Solid;

        private static void ValidateBorder(ExcelBorderLine? border, string name) {
            if (border is { } line && !Enum.IsDefined(typeof(ExcelBorderStyle), line.Style)) throw new ArgumentOutOfRangeException(name);
        }

        private static void ValidateEnum<T>(T? value, string name) where T : struct {
            if (value.HasValue && !Enum.IsDefined(typeof(T), value.Value)) throw new ArgumentOutOfRangeException(name);
        }

        private static void ValidateText(string? value, string name) {
            if (value == null) return;
            if (string.IsNullOrWhiteSpace(value)) throw new ArgumentException("Style text must not be empty.", name);
            try { XmlConvert.VerifyXmlChars(value); }
            catch (XmlException exception) { throw new ArgumentException("Style text must contain valid XML characters.", name, exception); }
        }
    }
}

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
        public ExcelUnderlineStyle? Underline { get; set; }
        /// <summary>Optional font family; null keeps the Normal font.</summary>
        public string? FontFamily { get; set; }
        /// <summary>Optional positive physical font size; null keeps the Normal font size.</summary>
        public OfficeLength? FontSize { get; set; }
        /// <summary>Optional font color.</summary>
        public OfficeColor? Color { get; set; }
        /// <summary>Optional solid background color.</summary>
        public OfficeColor? BackgroundColor { get; set; }
        /// <summary>Wraps text within the cell.</summary>
        public bool WrapText { get; set; }
        /// <summary>Optional horizontal alignment.</summary>
        public ExcelHorizontalAlignment? HorizontalAlignment { get; set; }
        /// <summary>Optional vertical alignment.</summary>
        public ExcelVerticalAlignment? VerticalAlignment { get; set; }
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

        internal ExcelStyleDefinition Snapshot() {
            ValidateEnum(Underline, nameof(Underline));
            ValidateEnum(HorizontalAlignment, nameof(HorizontalAlignment));
            ValidateEnum(VerticalAlignment, nameof(VerticalAlignment));
            if (FontSize.HasValue && FontSize.Value <= OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(FontSize), "Font size must be positive.");
            }
            ValidateText(FontFamily, nameof(FontFamily));
            ValidateText(NumberFormat, nameof(NumberFormat));
            return new ExcelStyleDefinition {
                Bold = Bold, Italic = Italic, Underline = Underline, FontFamily = FontFamily?.Trim(),
                FontSize = FontSize, Color = Color, BackgroundColor = BackgroundColor,
                WrapText = WrapText, HorizontalAlignment = HorizontalAlignment,
                VerticalAlignment = VerticalAlignment, NumberFormat = NumberFormat
            };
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

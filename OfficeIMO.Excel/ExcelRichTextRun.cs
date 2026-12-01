using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Describes a run of rich text inside a cell.
    /// </summary>
    public sealed class ExcelRichTextRun {
        private bool _bold;
        private bool _italic;
        private bool _underline;
        private bool _strikethrough;
        private ExcelUnderlineStyle? _underlineStyle;
        private OfficeLength? _fontSize;

        /// <summary>
        /// Creates a rich text run with the supplied text.
        /// </summary>
        public ExcelRichTextRun(string text) {
            Text = text ?? string.Empty;
        }

        /// <summary>Gets or sets the run text.</summary>
        public string Text { get; set; }
        /// <summary>Gets or sets whether the run is bold.</summary>
        public bool Bold {
            get => _bold;
            set {
                _bold = value;
                BoldSpecified = true;
            }
        }
        /// <summary>Gets or sets whether the run is italic.</summary>
        public bool Italic {
            get => _italic;
            set {
                _italic = value;
                ItalicSpecified = true;
            }
        }
        /// <summary>Gets or sets whether the run is underlined.</summary>
        public bool Underline {
            get => _underline;
            set {
                _underline = value;
                if (!value) {
                    _underlineStyle = ExcelUnderlineStyle.None;
                } else if (!_underlineStyle.HasValue || _underlineStyle == ExcelUnderlineStyle.None) {
                    _underlineStyle = ExcelUnderlineStyle.Single;
                }
                UnderlineSpecified = true;
            }
        }
        /// <summary>Gets or sets whether the run is struck through.</summary>
        public bool Strikethrough {
            get => _strikethrough;
            set {
                _strikethrough = value;
                StrikethroughSpecified = true;
            }
        }
        /// <summary>Gets or sets the run underline style.</summary>
        public ExcelUnderlineStyle? UnderlineStyle {
            get => _underlineStyle;
            set {
                _underlineStyle = value;
                if (value.HasValue) {
                    _underline = value != ExcelUnderlineStyle.None;
                    UnderlineSpecified = true;
                }
            }
        }
        /// <summary>Gets or sets the literal or theme-based run text color.</summary>
        public OfficeColor? Color { get; set; }
        /// <summary>Gets or sets the run typeface family name.</summary>
        public string? FontFamily { get; set; }
        /// <summary>Gets or sets the positive physical run font size; null inherits the cell font size.</summary>
        public OfficeLength? FontSize {
            get => _fontSize;
            set {
                if (value.HasValue && value.Value <= OfficeLength.Zero)
                    throw new ArgumentOutOfRangeException(nameof(FontSize), "Font size must be positive.");
                _fontSize = value;
            }
        }
        /// <summary>Gets or sets the run vertical text alignment.</summary>
        public ExcelVerticalTextAlignment? VerticalTextAlignment { get; set; }
        /// <summary>Gets or sets whether the run font uses outline text.</summary>
        public bool Outline { get; set; }
        /// <summary>Gets or sets whether the run font uses shadow text.</summary>
        public bool Shadow { get; set; }
        /// <summary>Gets or sets whether the run font uses condensed text.</summary>
        public bool Condense { get; set; }
        /// <summary>Gets or sets whether the run font uses extended text.</summary>
        public bool Extend { get; set; }
        /// <summary>Gets or sets the run font family classification byte.</summary>
        public byte? FontFamilyClassification { get; set; }
        /// <summary>Gets or sets the run font character set byte.</summary>
        public byte? FontCharacterSet { get; set; }

        internal bool BoldSpecified { get; private set; }
        internal bool ItalicSpecified { get; private set; }
        internal bool UnderlineSpecified { get; private set; }
        internal bool StrikethroughSpecified { get; private set; }

        /// <summary>
        /// Creates a plain rich text run.
        /// </summary>
        public static ExcelRichTextRun Plain(string text) => new ExcelRichTextRun(text);

        /// <summary>
        /// Changes the stored run text casing while preserving rich-text formatting.
        /// </summary>
        public ExcelRichTextRun TransformTextCase(OfficeTextCase textCase, CultureInfo? culture = null) {
            Text = OfficeTextCaseTransformer.Apply(Text, textCase, culture);
            return this;
        }

        internal static ExcelRichTextRun FromOpenXml(string text, object? properties, string? resolvedFontColor = null) =>
            FromMarkup(text, OfficeXmlNode.FromSdk(properties), resolvedFontColor);

        internal static ExcelRichTextRun FromMarkup(string text, OfficeXmlNode properties, string? resolvedFontColor = null) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode Property(string name) => properties.Child(spreadsheet, name);
            string? Value(string name) => Property(name).Attribute("val");
            bool Enabled(OfficeXmlNode property) => property.Exists && property.BooleanAttribute("val") != false;
            OfficeXmlNode color = Property("color");
            var result = new ExcelRichTextRun(text) {
                Color = ExcelColor.FromSpreadsheetColor(color.UInt32Attribute("theme"), color.DoubleAttribute("tint"),
                    color.Attribute("rgb"), resolvedFontColor),
                FontFamily = Value("rFont"),
                FontSize = Property("sz").DoubleAttribute("val") is double points ? OfficeLength.Points(points) : null,
                Outline = Enabled(Property("outline")),
                Shadow = Enabled(Property("shadow")),
                Condense = Enabled(Property("condense")),
                Extend = Enabled(Property("extend")),
                FontFamilyClassification = TryGetByte(Value("family"), out byte family) ? family : null,
                FontCharacterSet = TryGetByte(Value("charset"), out byte characterSet) ? characterSet : null
            };
            if (Value("vertAlign") is string alignment
                && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(alignment, out ExcelVerticalTextAlignment vertical)) {
                result.VerticalTextAlignment = vertical;
            }
            if (Property("b").Exists) result.Bold = Enabled(Property("b"));
            if (Property("i").Exists) result.Italic = Enabled(Property("i"));
            if (Property("strike").Exists) result.Strikethrough = Enabled(Property("strike"));
            if (Property("u").Exists) {
                ExcelUnderlineStyle underline = ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(Value("u") ?? "single", out ExcelUnderlineStyle parsed)
                    ? parsed : ExcelUnderlineStyle.Single;
                result.Underline = underline != ExcelUnderlineStyle.None;
                result.UnderlineStyle = underline;
            }
            return result;
        }

        /// <summary>Copies a run while retaining which direct Boolean properties were present.</summary>
        internal ExcelRichTextRun Clone(string? text = null) {
            var result = new ExcelRichTextRun(text ?? Text) {
                Color = Color,
                FontFamily = FontFamily,
                FontSize = FontSize,
                VerticalTextAlignment = VerticalTextAlignment,
                Outline = Outline,
                Shadow = Shadow,
                Condense = Condense,
                Extend = Extend,
                FontFamilyClassification = FontFamilyClassification,
                FontCharacterSet = FontCharacterSet
            };
            if (BoldSpecified) result.Bold = Bold;
            if (ItalicSpecified) result.Italic = Italic;
            if (UnderlineSpecified) {
                result.Underline = Underline;
                result.UnderlineStyle = UnderlineStyle;
            }
            if (StrikethroughSpecified) result.Strikethrough = Strikethrough;
            return result;
        }

        internal static void AppendFontMetadata(OfficeXmlNode properties, ExcelRichTextRun run) {
            OfficeXmlNode Append(string name) => properties.Append(properties.CreateElement(OfficeXmlNamespaces.SpreadsheetML, name));
            if (run.VerticalTextAlignment is { } alignment) Append("vertAlign").SetAttribute("val", alignment.ToOpenXmlToken());
            if (run.Outline) Append("outline");
            if (run.Shadow) Append("shadow");
            if (run.Condense) Append("condense");
            if (run.Extend) Append("extend");
            if (run.FontFamilyClassification is byte family) Append("family").SetUInt32Attribute("val", family);
            if (run.FontCharacterSet is byte charset) Append("charset").SetUInt32Attribute("val", charset);
        }

        private static bool TryGetByte(string? value, out byte result) {
            if (!string.IsNullOrWhiteSpace(value)
                && uint.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint parsed)
                && parsed <= byte.MaxValue) {
                result = checked((byte)parsed);
                return true;
            }

            result = 0;
            return false;
        }
    }
}

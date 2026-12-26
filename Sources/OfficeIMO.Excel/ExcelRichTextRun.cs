using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Describes a run of rich text inside a cell.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelRichTextRun {
        private bool _bold;
        private bool _italic;
        private bool _underline;
        private bool _strikethrough;
        private OfficeTextDecorationStyle? _underlineStyle;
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
                    _underlineStyle = OfficeTextDecorationStyle.None;
                } else if (!_underlineStyle.HasValue || _underlineStyle == OfficeTextDecorationStyle.None) {
                    _underlineStyle = OfficeTextDecorationStyle.Single;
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
        public OfficeTextDecorationStyle? UnderlineStyle {
            get => _underlineStyle;
            set {
                if (value.HasValue) _ = value.Value.ToOpenXmlToken();
                _underlineStyle = value;
                _underline = value.HasValue && value != OfficeTextDecorationStyle.None;
                UnderlineSpecified = value.HasValue;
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
        public OfficeTextBaseline? Baseline { get; set; }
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
        /// Whether the run was stored with a whole font, as Excel writes it: the typeface and size are present, so a
        /// property that is missing is off rather than taken from the cell.
        /// </summary>
        internal bool HasCompleteFont { get; private set; }

        /// <summary>
        /// Changes the stored run text casing while preserving rich-text formatting.
        /// </summary>
        public ExcelRichTextRun TransformTextCase(OfficeTextCase textCase, CultureInfo? culture = null) {
            Text = OfficeTextCaseTransformer.Apply(Text, textCase, culture);
            return this;
        }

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
                && ExcelTextFormattingTokens.TryParseOpenXmlValue(alignment, out OfficeTextBaseline vertical)) {
                result.Baseline = vertical;
            }
            if (Property("b").Exists) result.Bold = Enabled(Property("b"));
            if (Property("i").Exists) result.Italic = Enabled(Property("i"));
            if (Property("strike").Exists) result.Strikethrough = Enabled(Property("strike"));
            if (Property("u").Exists) {
                OfficeTextDecorationStyle underline = ExcelTextFormattingTokens.TryParseOpenXmlValue(Value("u") ?? "single", out OfficeTextDecorationStyle parsed)
                    ? parsed : OfficeTextDecorationStyle.Single;
                result.Underline = underline != OfficeTextDecorationStyle.None;
                result.UnderlineStyle = underline;
            }
            result.HasCompleteFont = result.FontFamily != null && result.FontSize.HasValue;
            return result;
        }

        /// <summary>
        /// Reads a run and resolves an indexed or tinted theme color, which a plain color value can't name, through
        /// the workbook's palette and theme.
        /// </summary>
        internal static ExcelRichTextRun FromMarkup(string text, OfficeXmlNode properties, ExcelPartRef? workbook) {
            OfficeXmlNode color = properties.Child(OfficeXmlNamespaces.SpreadsheetML, "color");
            bool resolves = color.HasAttribute("indexed") || (color.DoubleAttribute("tint") ?? 0D) != 0D;
            return FromMarkup(text, properties, resolves && workbook is ExcelPartRef part ? ExcelDocument.ResolveInspectedColor(color, part) : null);
        }

        /// <summary>
        /// Turns off what the font of the cell has on and a run with its own whole font leaves out, so the run doesn't
        /// inherit it where it is shown inside the cell.
        /// </summary>
        internal void ApplyOverCellFont(ExcelCellStyleInfo cellStyle) {
            if (!HasCompleteFont) return;
            if (!BoldSpecified && cellStyle.Bold) Bold = false;
            if (!ItalicSpecified && cellStyle.Italic) Italic = false;
            if (!UnderlineSpecified && cellStyle.Underline) Underline = false;
            if (!StrikethroughSpecified && cellStyle.Strikethrough) Strikethrough = false;
            if (Baseline == null && cellStyle.Baseline is not (null or OfficeTextBaseline.Normal)) Baseline = OfficeTextBaseline.Normal;
            // The automatic color is black. A cell that is black already leaves it to a table or rule that recolors the cell.
            if (Color == null && ExcelColor.TryFromArgb(cellStyle.FontColorArgb) is OfficeColor cellColor && cellColor != OfficeColor.Black) {
                Color = OfficeColor.Black;
            }
        }

        /// <summary>Copies a run while retaining which direct Boolean properties were present.</summary>
        internal ExcelRichTextRun Clone(string? text = null) {
            var result = new ExcelRichTextRun(text ?? Text) {
                Color = Color,
                FontFamily = FontFamily,
                FontSize = FontSize,
                Baseline = Baseline,
                Outline = Outline,
                Shadow = Shadow,
                Condense = Condense,
                Extend = Extend,
                FontFamilyClassification = FontFamilyClassification,
                FontCharacterSet = FontCharacterSet,
                HasCompleteFont = HasCompleteFont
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
            if (run.Baseline is { } alignment) Append("vertAlign").SetAttribute("val", alignment.ToOpenXmlToken());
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

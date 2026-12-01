using System.Text;
using System.Xml;

namespace OfficeIMO.Excel;

internal sealed partial class ExcelStylesheet {
    /// <summary>Allocates the fixed style positions and temporal variants used by the tabular writer.</summary>
    internal sealed class Tabular {
        private const int MaximumCellFormats = 64_000;
        private readonly ExcelStylesheet _stylesheet;
        private readonly OfficeTheme? _theme;
        private readonly OfficeXmlNode _fonts;
        private readonly OfficeXmlNode _fills;
        private readonly OfficeXmlNode _styleFormats;
        private readonly OfficeXmlNode _cellFormats;
        private readonly OfficeXmlNode _styles;
        private readonly uint[] _temporalFormats;
        private readonly Dictionary<(string Attribute, string Value), uint> _fillIds = new();
        private readonly Dictionary<(bool Bold, bool Italic, string? Underline, double Size, string? ColorAttribute,
            string? ColorValue, string Family), uint> _fontIds = new();
        private uint _styleCount = 1;
        private uint _cellFormatCount = 1;

        internal Tabular(OfficeTheme? theme) {
            _theme = theme;
            _stylesheet = Parse(Encoding.UTF8.GetBytes(ExcelDocument.CreatedStylesXml(theme)));
            OfficeXmlNode root = _stylesheet.Root;
            _fonts = StyleCollection(root, "fonts");
            _fills = StyleCollection(root, "fills");
            _styleFormats = StyleCollection(root, "cellStyleXfs");
            _cellFormats = StyleCollection(root, "cellXfs");
            _styles = StyleCollection(root, "cellStyles");

            _temporalFormats = new[] { _stylesheet.CustomNumberFormatId("yyyy-mm-dd hh:mm"),
                _stylesheet.CustomNumberFormatId("[h]:mm:ss"), 14U, 46U };
            OfficeXmlNode normalFormat = _cellFormats.FirstChild;
            foreach (uint numberFormat in _temporalFormats) AddCellFormat(normalFormat, 0, numberFormat);
        }

        internal ExcelTabularStylePlan.DeclaredStyle AddStyle(string name, ExcelStyleDefinition definition) {
            uint styleId = _styleCount++;
            uint numberFormat = definition.NumberFormat == null ? 0U : _stylesheet.CustomNumberFormatId(definition.NumberFormat);
            OfficeXmlNode format = AddStyleElement(_styleFormats, "xf");
            format.SetUInt32Attribute("numFmtId", numberFormat);
            format.SetUInt32Attribute("fontId", Font(definition));
            format.SetUInt32Attribute("fillId", definition.BackgroundColor is { } fill
                ? Fill(fill) : 0U);
            format.SetUInt32Attribute("borderId", 0U);
            if (definition.NumberFormat != null) format.SetBooleanAttribute("applyNumberFormat", true);
            format.SetBooleanAttribute("applyFont", true);
            if (definition.BackgroundColor.HasValue) format.SetBooleanAttribute("applyFill", true);
            if (definition.WrapText || definition.HorizontalAlignment.HasValue || definition.VerticalAlignment.HasValue) {
                format.SetBooleanAttribute("applyAlignment", true);
                OfficeXmlNode alignment = AddStyleElement(format, "alignment");
                if (definition.HorizontalAlignment is { } horizontal) alignment.SetAttribute("horizontal", horizontal.ToOpenXmlToken());
                if (definition.VerticalAlignment is { } vertical) alignment.SetAttribute("vertical", vertical.ToOpenXmlToken());
                alignment.SetBooleanAttribute("wrapText", definition.WrapText);
            }

            OfficeXmlNode style = AddStyleElement(_styles, "cellStyle");
            style.SetAttribute("name", name);
            style.SetUInt32Attribute("xfId", styleId);
            style.SetBooleanAttribute("hidden", false);

            string baseAttribute = StyleAttribute(AddCellFormat(format, styleId));
            var temporal = new string[_temporalFormats.Length];
            for (int index = 0; index < temporal.Length; index++) {
                temporal[index] = definition.NumberFormat != null
                    ? baseAttribute : StyleAttribute(AddCellFormat(format, styleId, _temporalFormats[index]));
            }

            if (_cellFormatCount > MaximumCellFormats) {
                throw new ArgumentException("Declared styles and their temporal variants exceed the 64,000 cell-format export limit.", "options");
            }
            return new ExcelTabularStylePlan.DeclaredStyle(baseAttribute, temporal);
        }

        private uint AddCellFormat(OfficeXmlNode source, uint styleId, uint? numberFormat = null) {
            // The writer addresses the default temporal formats at fixed positions.
            OfficeXmlNode cellFormat = AddStyleElement(_cellFormats, "xf");
            cellFormat.SetUInt32Attribute("numFmtId", numberFormat ?? source.UInt32Attribute("numFmtId"));
            cellFormat.SetUInt32Attribute("fontId", source.UInt32Attribute("fontId"));
            cellFormat.SetUInt32Attribute("fillId", source.UInt32Attribute("fillId"));
            cellFormat.SetUInt32Attribute("borderId", 0U);
            cellFormat.SetUInt32Attribute("xfId", styleId);
            if (numberFormat.HasValue || source.HasAttribute("applyNumberFormat")) cellFormat.SetBooleanAttribute("applyNumberFormat", true);
            if (source.HasAttribute("applyFont")) cellFormat.SetBooleanAttribute("applyFont", true);
            if (source.HasAttribute("applyFill")) cellFormat.SetBooleanAttribute("applyFill", true);
            if (source.HasAttribute("applyAlignment")) cellFormat.SetBooleanAttribute("applyAlignment", true);
            OfficeXmlNode alignment = StyleCollection(source, "alignment");
            if (alignment.Exists) cellFormat.Append(alignment.Clone());
            return _cellFormatCount++;
        }

        private uint Fill(OfficeColor color) {
            ExcelStyleColor resolved = ExcelStyleColor.From(color, _theme);
            var key = (resolved.Attribute, resolved.Value);
            if (_fillIds.TryGetValue(key, out uint id)) return id;

            id = _stylesheet.FindOrAppend(_fills, "fill", _stylesheet.SolidFill(resolved));
            _fillIds.Add(key, id);
            return id;
        }

        private uint Font(ExcelStyleDefinition definition) {
            OfficeTheme theme = _theme ?? OfficeTheme.Default;
            string? underline = definition.Underline is { } style && style != ExcelUnderlineStyle.None ? style.ToOpenXmlToken() : null;
            double size = definition.FontSize?.ToPoints() ?? theme.TypeScale.Body.ToPoints();
            ExcelStyleColor? color = definition.Color is { } value ? ExcelStyleColor.From(value, _theme) : null;
            string family = definition.FontFamily ?? theme.Fonts.Body.Family;
            var key = (definition.Bold, definition.Italic, underline, size, color?.Attribute, color?.Value, family);
            if (_fontIds.TryGetValue(key, out uint id)) return id;

            OfficeXmlNode font = _fonts.CreateElement(Spreadsheet, "font");
            if (definition.Bold) AddStyleElement(font, "b");
            if (definition.Italic) AddStyleElement(font, "i");
            if (underline != null) AddStyleElement(font, "u").SetAttribute("val", underline);
            AddStyleElement(font, "sz").SetDoubleAttribute("val", size);
            if (color is { } resolved) AddStyleElement(font, "color").SetAttribute(resolved.Attribute, resolved.Value);
            AddStyleElement(font, "name").SetAttribute("val", family);
            id = _stylesheet.FindOrAppend(_fonts, "font", font);
            _fontIds.Add(key, id);
            return id;
        }

        internal string WriteXml() {
            _styles.SetUInt32Attribute("count", _styleCount);
            _styleFormats.SetUInt32Attribute("count", _styleCount);
            _cellFormats.SetUInt32Attribute("count", _cellFormatCount);

            var output = new StringBuilder();
            using (var writer = XmlWriter.Create(output, new XmlWriterSettings { OmitXmlDeclaration = true })) {
                WriteElement(writer, _stylesheet.Root, depth: 0);
            }
            return output.ToString();
        }

        // The direct writer has always used this lexical form for its generated stylesheet.
        private static void WriteElement(XmlWriter writer, OfficeXmlNode element, int depth) {
            if (depth >= 5) throw new InvalidOperationException("Unexpected tabular stylesheet nesting.");
            writer.WriteStartElement("x", element.LocalName, element.NamespaceUri);
            foreach (var attribute in element.Attributes()) writer.WriteAttributeString(attribute.LocalName, attribute.Value);
            foreach (OfficeXmlNode child in element.Children()) WriteElement(writer, child, depth + 1);
            writer.WriteEndElement();
        }

        private static string StyleAttribute(uint id) => " s=\"" + XmlConvert.ToString(id) + "\"";
    }
}

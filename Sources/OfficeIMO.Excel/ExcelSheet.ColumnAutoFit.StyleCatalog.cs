using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal readonly record struct AutoFitFormat(uint? FontId, uint Rotation, uint Indent);

        /// <summary>Resolves AutoFit styles from SpreadsheetML, reading only attributes of the fonts and XFs actually used.</summary>
        internal sealed class AutoFitStyleCatalog {
            private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

            private readonly OfficeXmlNode[] _fonts;
            private readonly OfficeXmlNode[] _formats;
            private readonly Dictionary<uint, string?> _numberFormats;

            private AutoFitStyleCatalog(OfficeXmlNode root) {
                _fonts = Children(root, "fonts", "font");
                _formats = Children(root, "cellXfs", "xf");
                _numberFormats = new Dictionary<uint, string?>();
                foreach (OfficeXmlNode format in root.Child(Spreadsheet, "numFmts").Children(Spreadsheet, "numFmt")) {
                    _numberFormats[ReadUInt32(format, "numFmtId") ?? 0U] = format.Attribute("formatCode");
                }
            }

            internal static AutoFitStyleCatalog Read(OfficeXmlNode root) => new(root);

            /// <summary>Whether the catalog was read before the cell format at <paramref name="index"/> was added.</summary>
            internal bool LacksFormat(uint index) => index >= _formats.Length;

            internal static AutoFitStyleCatalog Parse(string stylesheet) {
                byte[] bytes = Encoding.UTF8.GetBytes(stylesheet);
                var tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
                var root = new OfficeXmlNode(tree, tree.Root);
                if (!root.Is(Spreadsheet, "styleSheet")) throw new InvalidDataException("Expected an Excel stylesheet for AutoFit.");
                return Read(root);
            }

            internal OfficeFontInfo? GetFont(uint index, float fallbackSize) {
                if (index >= _fonts.Length) return null;
                OfficeXmlNode font = _fonts[(int)index];
                string? family = font.Child(Spreadsheet, "name").Attribute("val");
                string? size = font.Child(Spreadsheet, "sz").Attribute("val");
                OfficeXmlNode underline = font.Child(Spreadsheet, "u");
                return new OfficeFontInfo(family, size == null ? fallbackSize : XmlConvert.ToDouble(size),
                    GetOfficeFontStyle(IsEnabled(font.Child(Spreadsheet, "b")), IsEnabled(font.Child(Spreadsheet, "i")),
                        !underline.IsNone && underline.Attribute("val") != "none"));
            }

            internal AutoFitFormat GetFormat(uint index) {
                OfficeXmlNode alignment = GetAlignment(index);
                return new AutoFitFormat(GetFontId(index), ReadUInt32(alignment, "textRotation") ?? 0U,
                    ReadUInt32(alignment, "indent") ?? 0U);
            }

            internal OfficeXmlNode GetAlignment(uint index) => index < _formats.Length
                ? _formats[(int)index].Child(Spreadsheet, "alignment") : default;

            internal uint? GetFontId(uint index) => index < _formats.Length ? ReadUInt32(_formats[(int)index], "fontId") : null;

            internal uint GetNumberFormatId(uint index) => index < _formats.Length
                ? ReadUInt32(_formats[(int)index], "numFmtId") ?? 0U
                : 0U;

            internal string? GetCustomNumberFormat(uint id) => _numberFormats.TryGetValue(id, out string? format) ? format : null;

            private static OfficeXmlNode[] Children(OfficeXmlNode root, string container, string name) {
                var nodes = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode node in root.Child(Spreadsheet, container).Children(Spreadsheet, name)) nodes.Add(node);
                return nodes.ToArray();
            }

            private static uint? ReadUInt32(OfficeXmlNode node, string name) =>
                node.Attribute(name) is string text ? XmlConvert.ToUInt32(text) : null;

            private static bool IsEnabled(OfficeXmlNode property) =>
                !property.IsNone && (property.Attribute("val") is not string value || XmlConvert.ToBoolean(value));
        }
    }
}

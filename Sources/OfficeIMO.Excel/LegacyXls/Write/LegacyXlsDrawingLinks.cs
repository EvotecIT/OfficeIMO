using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Writes the links of shapes, pictures, charts and groups of a worksheet as properties of their BIFF8 drawing objects.</summary>
    internal sealed class LegacyXlsDrawingLinks {
        internal const ushort LinkProperty = 0x0382, TooltipProperty = 0x038D, DisplayFlags = 0x03BF;
        private const uint IsButton = 0x00080008U;
        private const int MaximumTooltipLength = 255;

        private readonly ExcelSheet _sheet;
        private ExcelPartRef? _part;
        private Dictionary<string, string> _targets = new(StringComparer.Ordinal);

        internal LegacyXlsDrawingLinks(ExcelSheet sheet) => _sheet = sheet;

        /// <summary>Adds the link of a drawing and returns the display flags that go with it. A link the format can't hold is reported.</summary>
        /// <param name="table">The properties of the drawing.</param>
        /// <param name="names">The element that names the drawing and holds its link.</param>
        /// <param name="part">The part the relationship of the link belongs to.</param>
        internal uint Add(OfficeArtPropertyTableWriter table, OfficeXmlNode names, ExcelPartRef part) {
            if (names.Child(A, "hlinkHover").Exists) LegacyXlsPictureWriter.Omit(_sheet, "links of drawings that open when the pointer is over them");
            OfficeXmlNode link = names.Child(A, "hlinkClick");
            if (link.IsNone) return 0U;
            if (link.RelationshipAttribute("id") is not { Length: > 0 } id || !Targets(part).TryGetValue(id, out string? target)
                || LegacyXlsHyperlinkWriter.TryBuildDrawingLink(target) is not { } data) {
                LegacyXlsPictureWriter.Omit(_sheet, $"the target of the link on the drawing '{names.Attribute("name")}'");
                return 0U;
            }
            table.AddData(LinkProperty, data);
            string? tooltip = link.Attribute("tooltip");
            if (tooltip?.Length > MaximumTooltipLength) LegacyXlsPictureWriter.Omit(_sheet, "link tooltips of more than 255 characters");
            else table.AddText(TooltipProperty, tooltip);
            return IsButton;
        }

        /// <summary>The records of the properties. Excel stores the tooltip of a link, and that a fill turns with its shape, in a table of their own.</summary>
        internal static byte[] BuildTables(OfficeArtPropertyTableWriter table) {
            const uint fillTurnsWithShape = 0x00200020U;
            OfficeArtPropertyTableWriter main = new(), other = new();
            foreach ((ushort id, uint value, byte[]? data) in table.Properties) {
                if ((id & 0x3FFF) == TooltipProperty) {
                    other.Add(id, value, data);
                    continue;
                }
                main.Add(id, id == 0x01bf ? value & ~fillTurnsWithShape : value, data);
                if (id == 0x01bf && (value & fillTurnsWithShape) == fillTurnsWithShape) other.Add(id, fillTurnsWithShape);
            }
            byte[] first = BuildOfficeArtRecord(0xf00b, checked((ushort)main.Count), version: 0x03, main.ToPayload());
            return other.Count == 0 ? first
                : Combine(first, BuildOfficeArtRecord(0xf122, checked((ushort)other.Count), version: 0x03, other.ToPayload()));
        }

        private Dictionary<string, string> Targets(ExcelPartRef part) {
            if (_part is { } known && known == part) return _targets;
            _part = part;
            _targets = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach ((string id, Uri target, _) in part.Hyperlinks()) _targets[id] = ExcelPartRef.TargetText(target);
            return _targets;
        }
    }
}

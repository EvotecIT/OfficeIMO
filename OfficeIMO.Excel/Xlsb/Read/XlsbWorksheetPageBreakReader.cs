using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>Decodes RWBRK and COLBRK collections (MS-XLSB 2.4.197, 2.4.25, 2.4.315) into rowBreaks and colBreaks.</summary>
    internal sealed class XlsbWorksheetPageBreakReader {
        private const int BrtBeginRwBrk = 392;
        private const int BrtEndRwBrk = 393;
        private const int BrtBeginColBrk = 394;
        private const int BrtEndColBrk = 395;
        private const int BrtBrk = 396;

        private readonly XlsbWorksheetFeatureReader _owner;
        private OfficeXmlNode _current;
        private bool _sawRows;
        private bool _sawColumns;

        internal XlsbWorksheetPageBreakReader(XlsbWorksheetFeatureReader owner) => _owner = owner;

        internal bool TryRead(XlsbRecord record) {
            switch (record.Type) {
                case BrtBeginRwBrk:
                case BrtBeginColBrk:
                    bool rows = record.Type == BrtBeginRwBrk;
                    if (_current.Exists || (rows ? _sawRows : _sawColumns) || record.Data.Length != 8) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains an invalid or repeated page-break collection.");
                    }
                    if (rows) _sawRows = true; else _sawColumns = true;
                    _current = _owner.CreateFeature(rows ? "rowBreaks" : "colBreaks");
                    return true;
                case BrtBrk:
                    if (_current.IsNone || record.Data.Length != 20) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains a BrtBrk record outside a page-break collection.");
                    }
                    OfficeXmlNode item = XlsbWorksheetMarkup.Append(_current, "brk");
                    item.SetUInt32Attribute("id", BitConverter.ToUInt32(record.Data, 0));
                    item.SetUInt32Attribute("min", BitConverter.ToUInt32(record.Data, 4));
                    item.SetUInt32Attribute("max", BitConverter.ToUInt32(record.Data, 8));
                    if (BitConverter.ToUInt32(record.Data, 12) != 0) item.SetBooleanAttribute("man", true);
                    if (BitConverter.ToUInt32(record.Data, 16) != 0) item.SetBooleanAttribute("pt", true);
                    return true;
                case BrtEndRwBrk:
                case BrtEndColBrk:
                    if (_current.IsNone || (record.Type == BrtEndRwBrk) != (_current.LocalName == "rowBreaks")) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains an unmatched page-break end record.");
                    }
                    var breaks = _current.Children(OfficeXmlNamespaces.SpreadsheetML, "brk");
                    int count = breaks.Count;
                    if (count != 0) {
                        uint manual = 0;
                        foreach (OfficeXmlNode pageBreak in breaks) {
                            if (pageBreak.BooleanAttribute("man") == true) manual++;
                        }
                        _current.SetUInt32Attribute("count", (uint)count);
                        _current.SetUInt32Attribute("manualBreakCount", manual);
                        _owner.Sheet.AddFeatureElement(_current);
                    }
                    _current = default;
                    return true;
                default:
                    return false;
            }
        }

        internal void Complete() {
            if (_current.Exists) {
                throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains an unterminated page-break collection.");
            }
        }
    }
}

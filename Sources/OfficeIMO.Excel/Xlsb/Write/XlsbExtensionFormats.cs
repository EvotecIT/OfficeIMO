using OfficeIMO.Excel.Xlsb.Styles;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// The differential formats of Excel 2010 rules. Excel writes the format of such a rule behind it and in the ordinary
    /// collection of the workbook, and the number in the rule means the ordinary one.
    /// </summary>
    internal sealed class XlsbExtensionFormats {
        // MS-XLSB 2.4.57 and 2.4.360 describe a collection for these formats. Excel doesn't look at it, but earlier versions
        // of this library wrote it, so it is still read.
        internal const int BrtDXF14 = 1171, BrtBeginDXF14s = 1172, BrtEndDXF14s = 1173;
        private readonly OfficeXmlNode _stylesheet;
        private readonly HashSet<int>? _partial;
        private readonly List<XlsbGeneratedRecord> _added = new List<XlsbGeneratedRecord>();
        private Dictionary<string, uint>? _indexes;
        private int _existing;

        /// <summary>Continues the formats of a stylesheet as it is written; a workbook without one can't take any.</summary>
        /// <param name="stylesheet">The style sheet.</param>
        /// <param name="partial">The formats that hold more in the file than the style sheet shows, so no rule is matched to them.</param>
        internal XlsbExtensionFormats(OfficeXmlNode stylesheet, HashSet<int>? partial = null) {
            _stylesheet = stylesheet;
            _partial = partial;
        }

        /// <summary>Finds the number of a format in the ordinary collection and gives its record.</summary>
        internal uint GetOrAdd(OfficeXmlNode format, out XlsbGeneratedRecord record) {
            if (_stylesheet.IsNone) throw new NotSupportedException("Native XLSB rewriting cannot add a rule format to a workbook without a style table.");
            record = XlsbDifferentialFormatCodec.CreateRecord(format);
            _indexes ??= ReadExisting();
            string key = Convert.ToBase64String(record.Payload);
            if (!_indexes.TryGetValue(key, out uint index)) {
                _indexes.Add(key, index = (uint)(_existing + _added.Count));
                _added.Add(record);
            }
            return index;
        }

        private Dictionary<string, uint> ReadExisting() {
            var indexes = new Dictionary<string, uint>(StringComparer.Ordinal);
            foreach (OfficeXmlNode format in XlsbStylesheetPartWriter.DifferentialFormats(_stylesheet)) {
                uint index = (uint)_existing++;
                if (IsPartial(index)) continue;
                try {
                    string key = Convert.ToBase64String(XlsbDifferentialFormatCodec.CreateRecord(format).Payload);
                    if (!indexes.ContainsKey(key)) indexes.Add(key, index);
                } catch (NotSupportedException) {
                    // Such a format stays in the file, but no rule is matched to it.
                }
            }
            return indexes;
        }

        /// <summary>Whether a format holds more in the file than the style sheet shows, so a copy of it would lose that.</summary>
        internal bool IsPartial(uint index) => index <= int.MaxValue && _partial?.Contains((int)index) == true;

        internal bool HasAdditions => _added.Count != 0;

        /// <summary>Adds the new formats to a Styles part.</summary>
        internal byte[] Apply(byte[] stylesheet, long maximumBytes) =>
            XlsbStylesheetRewritePlan.AppendDifferentialFormats(stylesheet, _existing, _added, maximumBytes);
    }
}

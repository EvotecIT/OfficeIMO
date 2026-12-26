using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Styles;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// The differential formats of Excel 2010 rules. A rule holds its own format in SpreadsheetML and names one of a
    /// workbook-wide DXF14S collection (MS-XLSB 2.4.57, 2.4.360) in XLSB.
    /// </summary>
    internal sealed class XlsbExtensionFormats {
        internal const int BrtDXF14 = 1171, BrtBeginDXF14s = 1172, BrtEndDXF14s = 1173;
        private const int BrtEndDxfs = 506, BrtEndStyleSheet = 279, BrtBeginStyleSheetExt14 = 1131;
        private readonly Dictionary<string, uint> _indexes = new Dictionary<string, uint>(StringComparer.Ordinal);
        private readonly List<byte[]> _added = new List<byte[]>();
        private readonly int _sourceCount;
        private readonly bool _hasStylesheet;

        /// <summary>Starts the collection of a new workbook.</summary>
        internal XlsbExtensionFormats() => _hasStylesheet = true;

        /// <summary>Continues the collection of a loaded workbook, which may have no stylesheet to add formats to.</summary>
        internal XlsbExtensionFormats(Model.XlsbStylesheet? source) {
            _hasStylesheet = source != null;
            _sourceCount = source?.ExtensionFormats.Count ?? 0;
            for (int index = 0; index < _sourceCount; index++) {
                // A rule that shared a partly read format would also get the properties that could not be read.
                if (source!.PartialExtensionFormats.Contains(index)) continue;
                try {
                    string key = Convert.ToBase64String(XlsbDifferentialFormatCodec.CreateRecord(source.ExtensionFormats[index]).Payload);
                    if (!_indexes.ContainsKey(key)) _indexes.Add(key, (uint)index);
                } catch (NotSupportedException) {
                    // Such a format stays in the file, but no rule is matched to it.
                }
            }
        }

        internal uint GetOrAdd(OfficeXmlNode format) {
            if (!_hasStylesheet) throw new NotSupportedException("Native XLSB rewriting cannot add a rule format to a workbook without a style table.");
            byte[] payload = XlsbDifferentialFormatCodec.CreateRecord(format).Payload;
            string key = Convert.ToBase64String(payload);
            if (!_indexes.TryGetValue(key, out uint index)) {
                _indexes.Add(key, index = (uint)(_sourceCount + _added.Count));
                _added.Add(payload);
            }
            return index;
        }

        internal bool HasAdditions => _added.Count != 0;

        /// <summary>Adds the new formats to a Styles part.</summary>
        internal byte[] Apply(byte[] stylesheet, long maximumBytes) {
            using var input = new MemoryStream(stylesheet, writable: false);
            List<XlsbRecord> records = XlsbRecordReader.ReadAll(input).ToList();
            int end = records.FindIndex(static record => record.Type == BrtEndDXF14s);
            bool exists = end >= 0;
            if (!exists) {
                // The collection follows the slicer styles and precedes everything that later versions added.
                end = records.FindLastIndex(static record => record.Type == BrtEndDxfs) + 1;
                while (records[end].Type != BrtEndStyleSheet && !(records[end].Type == XlsbFutureRecord.BrtFRTBegin && records[end + 1].Type != BrtBeginStyleSheetExt14)) end++;
            }
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            for (int index = 0; index < records.Count; index++) {
                XlsbRecord record = records[index];
                if (index == end) {
                    if (!exists) {
                        Write(output, XlsbFutureRecord.Begin2010);
                        Write(output, Begin());
                    }
                    foreach (byte[] format in _added) {
                        var payload = new byte[4 + format.Length];
                        Buffer.BlockCopy(format, 0, payload, 4, format.Length);
                        XlsbRecordWriter.Write(output, BrtDXF14, payload);
                    }
                    if (!exists) {
                        XlsbRecordWriter.Write(output, BrtEndDXF14s);
                        Write(output, XlsbFutureRecord.End);
                    }
                }
                if (record.Type == BrtBeginDXF14s) Write(output, Begin());
                else XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
            return output.ToArray();
        }

        private XlsbGeneratedRecord Begin() {
            using var payload = new MemoryStream(8);
            XlsbFutureRecord.WriteHeader(payload);
            XlsbPayloadWriter.WriteUInt32(payload, checked((uint)(_sourceCount + _added.Count)));
            return new XlsbGeneratedRecord(BrtBeginDXF14s, payload.ToArray());
        }

        private static void Write(Stream output, XlsbGeneratedRecord record) => XlsbRecordWriter.Write(output, record.Type, record.Payload);
    }
}

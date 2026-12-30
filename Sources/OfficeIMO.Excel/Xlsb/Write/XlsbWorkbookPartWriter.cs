using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Writes the workbook-level BIFF12 records for a newly generated XLSB package.</summary>
    internal static class XlsbWorkbookPartWriter {
        private const int BrtBeginBook = 131;
        private const int BrtEndBook = 132;
        private const int BrtBeginBundleShs = 143;
        private const int BrtEndBundleShs = 144;
        private const int BrtWbProp = 153;
        private const int BrtBundleSh = 156;

        internal static byte[] Create(
            IReadOnlyList<ExcelSheet> sheets,
            XlsbTabOrder tabs,
            bool uses1904DateSystem,
            XlsbWriteReservation? reservation,
            OfficeXmlNode workbookProperties,
            OfficeXmlNode workbookViews,
            OfficeXmlNode workbookProtection,
            OfficeXmlNode calculationProperties,
            (uint WarnBelow, uint Set)? compatibilityVersion,
            IReadOnlyList<XlsbGeneratedRecord> pivotCaches,
            IReadOnlyList<XlsbGeneratedRecord> filterControls,
            XlsbNewWorkbookFormulaContext formulas) {
            ArgumentNullException.ThrowIfNull(sheets);
            if (sheets.Count == 0) throw new NotSupportedException("Native XLSB generation requires at least one worksheet.");

            using var output = new MemoryStream(Math.Max(256, sheets.Count * 64));
            XlsbRecordWriter.Write(output, BrtBeginBook);
            reservation?.Write(output);
            XlsbRecordWriter.Write(output, BrtWbProp, XlsbWorkbookProperties.CreatePayload(workbookProperties, uses1904DateSystem));
            XlsbWorkbookProtectionWriter.Write(output, workbookProtection);
            XlsbWorkbookViewWriter.Write(output, workbookViews, tabs.Tabs.Count);
            XlsbRecordWriter.Write(output, BrtBeginBundleShs);
            for (int index = 0; index < tabs.Tabs.Count; index++) {
                XlsbTabOrder.Tab tab = tabs.Tabs[index];
                XlsbRecordWriter.Write(output, BrtBundleSh, CreateBundleSheetPayload(tab.Name, index, tab.RelationshipId, tab.State));
            }
            XlsbRecordWriter.Write(output, BrtEndBundleShs);
            XlsbDefinedNameWriter.Write(output, sheets, formulas, tabs);
            XlsbCalculationPropertiesWriter.Write(output, calculationProperties);
            foreach (XlsbGeneratedRecord record in pivotCaches) XlsbRecordWriter.Write(output, record.Type, record.Payload);
            foreach (XlsbGeneratedRecord record in filterControls) XlsbRecordWriter.Write(output, record.Type, record.Payload);
            XlsbCompatibilityVersionCodec.Write(output, compatibilityVersion);
            XlsbRecordWriter.Write(output, BrtEndBook);
            return output.ToArray();
        }

        internal static byte[] CreateDirectTabular(string sheetName, bool uses1904DateSystem) {
            return CreateDirectTabular(new[] { sheetName }, uses1904DateSystem);
        }

        internal static byte[] CreateDirectTabular(IReadOnlyList<string> names, bool uses1904DateSystem,
            ExcelStreamingFormulaReferences? references = null) {
            if (names.Count == 0) throw new ArgumentException("A workbook needs a worksheet.", nameof(names));
            using var output = new MemoryStream(Math.Max(256, names.Count * 64));
            XlsbRecordWriter.Write(output, BrtBeginBook);
            XlsbRecordWriter.Write(output, BrtWbProp, XlsbWorkbookProperties.CreatePayload(OfficeXmlNode.None, uses1904DateSystem));
            XlsbRecordWriter.Write(output, BrtBeginBundleShs);
            for (int index = 0; index < names.Count; index++) {
                if (string.IsNullOrEmpty(names[index])) throw new ArgumentException("Worksheet names are required.", nameof(names));
                XlsbRecordWriter.Write(output, BrtBundleSh, CreateBundleSheetPayload(names[index], index,
                    "rId" + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)));
            }
            XlsbRecordWriter.Write(output, BrtEndBundleShs);
            if (references != null) XlsbDefinedNameWriter.WriteStreaming(output, names, references);
            XlsbRecordWriter.Write(output, BrtEndBook);
            return output.ToArray();
        }

        private static byte[] CreateBundleSheetPayload(string sheetName, int index, string relationshipId, uint state = 0U) {
            using var payload = new MemoryStream(32 + (relationshipId.Length + sheetName.Length) * 2);
            WriteUInt32(payload, state);
            WriteUInt32(payload, checked((uint)(index + 1)));
            WriteWideString(payload, relationshipId);
            WriteWideString(payload, sheetName);
            return payload.ToArray();
        }

        private static void WriteWideString(Stream stream, string value) {
            WriteUInt32(stream, checked((uint)value.Length));
            byte[] bytes = Encoding.Unicode.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }
    }
}

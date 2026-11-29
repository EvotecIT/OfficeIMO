using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static void WriteWorkbookOptionRecords(Stream stream, OfficeXmlNode properties) {
            WriteUInt16Record(stream, 0x0040,
                properties.BooleanAttribute("backupFile") == true ? (ushort)1 : (ushort)0);
            ushort showObjects = properties.Attribute("showObjects") switch { "none" => 2, "placeholders" => 1, _ => 0 };
            WriteUInt16Record(stream, 0x008d, showObjects);
        }

        private static void WriteWorkbookPostCalculationOptionRecords(Stream stream, OfficeXmlNode properties) {
            WriteUInt16Record(stream, 0x01b7,
                properties.BooleanAttribute("refreshAllConnections") == true ? (ushort)1 : (ushort)0);
            WriteUInt16Record(stream, 0x00da, BuildBookBoolFlags(properties));
        }

        private static ushort BuildBookBoolFlags(OfficeXmlNode properties) {
            ushort flags = 0;

            if (properties.BooleanAttribute("saveExternalLinkValues") == false) {
                flags |= 0x0001;
            }

            if (properties.BooleanAttribute("showBorderUnselectedTables") == false) {
                flags |= 0x0100;
            }

            return flags;
        }
    }
}

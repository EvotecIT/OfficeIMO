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

        /// <summary>Writes the BookExt record of a workbook that removes personal information when it is saved.</summary>
        private static void WriteBookExtensionRecord(Stream stream, OfficeXmlNode properties) {
            if (properties.BooleanAttribute("filterPrivacy") != true) return;

            var payload = new byte[22];
            payload[0] = 0x63;
            payload[1] = 0x08;
            payload[12] = 22;
            payload[16] = 0x04; // fFilterPrivacy
            payload[20] = 0x02; // fShowInkAnnotation, on by default
            WriteRecord(stream, 0x0863, payload);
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

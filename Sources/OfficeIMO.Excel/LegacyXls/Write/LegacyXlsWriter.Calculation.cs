using System.Buffers.Binary;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static void WriteWorkbookCalculationSettingsRecords(Stream stream, OfficeXmlNode properties) {
            WriteUInt16Record(stream, 0x000e,
                properties.BooleanAttribute("fullPrecision") == false ? (ushort)0 : (ushort)1);
        }

        private static void WriteWorksheetCalculationSettingsRecords(Stream stream, OfficeXmlNode properties) {
            ushort mode = properties.Attribute("calcMode") switch { "manual" => 0, "autoNoTable" => 2, _ => 1 };
            WriteUInt16Record(stream, 0x000d, mode);

            uint iterationCount = properties.UInt32Attribute("iterateCount") ?? 100U;
            if (iterationCount > short.MaxValue) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.Calculation, null, "Native XLS saving supports calculation iteration counts up to 32,767.");
                iterationCount = 100U;
            }
            WriteUInt16Record(stream, 0x000c, (ushort)iterationCount);

            WriteUInt16Record(stream, 0x000f,
                properties.Attribute("refMode") == "R1C1" ? (ushort)0 : (ushort)1);

            WriteUInt16Record(stream, 0x0011,
                properties.BooleanAttribute("iterate") == true ? (ushort)1 : (ushort)0);

            double iterateDelta = properties.DoubleAttribute("iterateDelta") ?? 0.001d;
            if (double.IsNaN(iterateDelta) || double.IsInfinity(iterateDelta) || iterateDelta < 0d) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.Calculation, null, "Native XLS saving requires a non-negative finite calculation iteration delta.");
                iterateDelta = 0.001d;
            }
            WriteRecord(stream, 0x0010, BuildDoublePayload(iterateDelta));

            WriteUInt16Record(stream, 0x005f,
                properties.BooleanAttribute("calcOnSave") == false ? (ushort)0 : (ushort)1);
        }

        private static void WriteWorksheetCalculationRecords(Stream stream, OfficeXmlNode workbookProperties, ExcelSheet sheet) {
            OfficeXmlNode properties = ExcelPartRef.Worksheet(sheet).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetCalcPr");
            if (properties.BooleanAttribute("fullCalcOnLoad") == true || workbookProperties.BooleanAttribute("fullCalcOnLoad") == true
                || workbookProperties.BooleanAttribute("forceFullCalc") == true
                || workbookProperties.BooleanAttribute("calcCompleted") == false) {
                WriteUInt16Record(stream, 0x005e, 0);
            }
        }

        private static void WriteUInt16Record(Stream stream, ushort type, ushort value) {
#if NET8_0_OR_GREATER
            Span<byte> record = stackalloc byte[6];
            BinaryPrimitives.WriteUInt16LittleEndian(record, type);
            BinaryPrimitives.WriteUInt16LittleEndian(record.Slice(2), sizeof(ushort));
            BinaryPrimitives.WriteUInt16LittleEndian(record.Slice(4), value);
            stream.Write(record);
#else
            WriteUInt16(stream, type);
            WriteUInt16(stream, sizeof(ushort));
            WriteUInt16(stream, value);
#endif
        }

        private static byte[] BuildInt16Payload(short value) {
            using var stream = new MemoryStream();
            WriteInt16(stream, value);
            return stream.ToArray();
        }
    }
}

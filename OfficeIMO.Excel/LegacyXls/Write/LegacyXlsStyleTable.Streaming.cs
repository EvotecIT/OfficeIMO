using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.ExcelStylesheet;

namespace OfficeIMO.Excel.LegacyXls.Write;

internal sealed partial class LegacyXlsStyleTable {
    internal const int StreamingStyleCount = 5;

    // Binary row writers use only the generated plain, date and duration styles.
    internal static LegacyXlsStyleTable CreateStreaming(OfficeXmlNode stylesheet, ushort fontIndex) {
        var map = new Dictionary<uint, ushort>(StreamingStyleCount);
        var formats = new Dictionary<ushort, byte[]>();
        var records = new List<byte[]>(BuildRequiredStyleXfPayloads());
        uint index = 0;
        foreach (OfficeXmlNode format in StyleChildren(StyleCollection(stylesheet, "cellXfs"), "xf")) {
            uint numberFormatId = format.UInt32Attribute("numFmtId") ?? 0U;
            // The generated styles use BIFF8 built-ins and explicitly authored custom formats.
            string? customCode = numberFormatId >= ExcelBuiltInNumberFormats.FirstCustomId
                ? NumberFormatCode(stylesheet, numberFormatId)
                : null;
            ushort numberFormat = ResolveNumberFormatId(index, numberFormatId, customCode, formats);
            map.Add(index, checked((ushort)records.Count));
            records.Add(BuildXfPayload(numberFormat, fontIndex, fontIndex != 0 || format.BooleanAttribute("applyFont") == true,
                FillInfo.None, AlignmentInfo.None, BorderInfo.None, ProtectionInfo.Default));
            if (++index == StreamingStyleCount) break;
        }

        if (index != StreamingStyleCount) throw new InvalidDataException("The generated XLS stylesheet is missing one or more streaming cell styles.");
        return new LegacyXlsStyleTable(map, formats.OrderBy(pair => pair.Key).Select(pair => pair.Value).ToArray(),
            records, [BuildNormalStylePayload()]);
    }
}

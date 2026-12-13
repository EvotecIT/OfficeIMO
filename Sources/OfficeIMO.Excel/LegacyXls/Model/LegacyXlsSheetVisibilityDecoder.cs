using OfficeIMO.Excel.Legacy;

namespace OfficeIMO.Excel.LegacyXls.Model {
    internal static class LegacyXlsSheetVisibilityDecoder {
        internal static XlsSheetVisibility? ToKind(byte visibility) {
            switch (visibility) {
                case 0x00: return XlsSheetVisibility.Visible;
                case 0x01: return XlsSheetVisibility.Hidden;
                case 0x02: return XlsSheetVisibility.VeryHidden;
                default: return null;
            }
        }

        internal static string ToName(byte visibility) {
            XlsSheetVisibility? kind = ToKind(visibility);
            return kind.HasValue ? kind.Value.ToString() : $"Visibility:0x{visibility:X2}";
        }
    }
}

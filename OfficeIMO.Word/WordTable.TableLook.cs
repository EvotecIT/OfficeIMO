using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public partial class WordTable {
        private const int NativeDefaultTableLook = 0x04A0;
        private const int ExpandedDefaultTableLook = 0x07E0;
        private const int TableLookFirstRow = 0x0020;
        private const int TableLookLastRow = 0x0040;
        private const int TableLookFirstColumn = 0x0080;
        private const int TableLookLastColumn = 0x0100;
        private const int TableLookNoHorizontalBand = 0x0200;
        private const int TableLookNoVerticalBand = 0x0400;

        private static readonly (string Name, int Flag)[] TableLookFlags = {
            ("firstRow", TableLookFirstRow), ("lastRow", TableLookLastRow),
            ("firstColumn", TableLookFirstColumn), ("lastColumn", TableLookLastColumn),
            ("noHBand", TableLookNoHorizontalBand), ("noVBand", TableLookNoVerticalBand)
        };

        /// <summary>Reads the first-row role without constructing another table wrapper.</summary>
        internal static bool HasFirstRowFormatting(OfficeXmlNode table) =>
            (GetTableLookMask(table.WChild("tblPr").WChild("tblLook")) & TableLookFirstRow) != 0;

        private bool? GetTableLookFlag(int flag) => (GetTableLookMask(this.Node().WChild("tblPr").WChild("tblLook")) & flag) == flag;

        private void SetTableLookFlag(int flag, bool? value) {
            if (!value.HasValue) return;
            OfficeXmlNode properties = this.Node().GetOrPrependChild(W, "tblPr");
            OfficeXmlNode look = properties.WChild("tblLook");
            int mask = GetTableLookMask(look);
            if (look.IsNone) look = properties.AddOrdered(W, "tblLook", WTblPrView.Order);
            mask = value.Value ? mask | flag : mask & ~flag;
            look.SetAttribute(W, "val", mask.ToString("X4", CultureInfo.InvariantCulture));
            foreach (var entry in TableLookFlags) look.RemoveAttribute(W, entry.Name);
        }

        /// <summary>Reads Word's defaults. Expanded attributes collectively replace the packed mask and default on.</summary>
        internal static int GetTableLookMask(OfficeXmlNode look) {
            if (look.IsNone) return NativeDefaultTableLook;
            bool expanded = false;
            int mask = ExpandedDefaultTableLook;
            foreach (var entry in TableLookFlags) {
                string? token = look.WAttr(entry.Name);
                if (token == null) continue;
                expanded = true;
                if (ParseOnOff(token) == false) mask &= ~entry.Flag;
            }
            if (expanded) return mask;

            string? value = look.WVal();
            if (string.IsNullOrWhiteSpace(value)) return NativeDefaultTableLook;
            return int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int parsed) ? parsed : 0;
        }
    }
}

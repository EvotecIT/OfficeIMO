using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The header of records that newer Excel versions added (FRTHeader, MS-XLSB 2.5.61), which holds the ranges and formulas
    /// of the record, and the worksheet extensions stored in such records.
    /// </summary>
    internal static class XlsbFutureRecord {
        internal const int BrtFRTBegin = 35, BrtFRTEnd = 36;
        internal const string Excel2010 = ExcelSheet.Spreadsheet2010Namespace;
        private const uint HasRanges = 0x2, HasFormulas = 0x4, KnownFlags = HasRanges | HasFormulas;
        // Of a range list, that it moves with inserted and deleted cells; of a formula, a bit that is always set.
        private const uint Adjusts = 0x2;

        internal static XlsbGeneratedRecord Begin2010 => new(BrtFRTBegin, new byte[] { 0x02, 0x0E, 0, 0 });

        internal static XlsbGeneratedRecord End => new(BrtFRTEnd, Array.Empty<byte>());

        /// <param name="payload">The record to start.</param>
        /// <param name="references">The ranges, or null for a record without any.</param>
        /// <param name="sheetName">The worksheet, for messages.</param>
        /// <param name="purpose">What the ranges are for.</param>
        /// <param name="formulas">Encoded formulas: token size, tokens, extra size and extra data.</param>
        internal static void WriteHeader(MemoryStream payload, string? references = null, string sheetName = "", string purpose = "", params byte[][] formulas) {
            XlsbPayloadWriter.WriteUInt32(payload, (references != null ? HasRanges : 0U) | (formulas.Length != 0 ? HasFormulas : 0U));
            if (references != null) {
                XlsbPayloadWriter.WriteUInt32(payload, 1U);
                XlsbPayloadWriter.WriteUInt32(payload, Adjusts);
                XlsbPayloadWriter.WriteSqRfX(payload, references, sheetName, purpose, int.MaxValue);
            }
            if (formulas.Length == 0) return;
            XlsbPayloadWriter.WriteUInt32(payload, (uint)formulas.Length);
            foreach (byte[] formula in formulas) {
                // Both sizes come before the tokens here.
                int tokens = checked((int)BitConverter.ToUInt32(formula, 0));
                XlsbPayloadWriter.WriteUInt32(payload, Adjusts);
                payload.Write(formula, 0, 4);
                payload.Write(formula, 4 + tokens, 4);
                payload.Write(formula, 4, tokens);
                payload.Write(formula, 8 + tokens, formula.Length - 8 - tokens);
            }
        }

        /// <summary>Reads a header and moves <paramref name="offset"/> behind it. The formulas have the layout that <see cref="WriteHeader"/> takes.</summary>
        internal static (string? References, IReadOnlyList<byte[]> Formulas) ReadHeader(byte[] payload, ref int offset, string partName) {
            uint flags = ReadUInt32(payload, ref offset, partName);
            if ((flags & ~KnownFlags) != 0) throw new InvalidDataException($"A future record in '{partName}' has ranges or relationships in an unexpected place.");
            string? references = null;
            if ((flags & HasRanges) != 0) {
                if (ReadUInt32(payload, ref offset, partName) != 1U) throw new InvalidDataException($"A future record in '{partName}' has more than one range list.");
                ReadUInt32(payload, ref offset, partName);
                references = XlsbWorksheetFeatureReader.ReadSqRfX(payload, ref offset, partName);
            }
            var formulas = new List<byte[]>();
            uint count = (flags & HasFormulas) != 0 ? ReadUInt32(payload, ref offset, partName) : 0U;
            for (uint index = 0; index < count; index++) {
                ReadUInt32(payload, ref offset, partName);
                uint tokens = ReadUInt32(payload, ref offset, partName), extra = ReadUInt32(payload, ref offset, partName);
                if ((ulong)tokens + extra > (ulong)(payload.Length - offset)) throw new InvalidDataException($"A formula in '{partName}' is truncated.");
                var formula = new byte[checked(8 + (int)tokens + (int)extra)];
                Buffer.BlockCopy(BitConverter.GetBytes(tokens), 0, formula, 0, 4);
                Buffer.BlockCopy(payload, offset, formula, 4, (int)tokens);
                Buffer.BlockCopy(BitConverter.GetBytes(extra), 0, formula, 4 + (int)tokens, 4);
                Buffer.BlockCopy(payload, offset + (int)tokens, formula, 8 + (int)tokens, (int)extra);
                offset += (int)(tokens + extra);
                formulas.Add(formula);
            }
            return (references, formulas);
        }

        private static uint ReadUInt32(byte[] payload, ref int offset, string partName) {
            if (offset > payload.Length - 4) throw new InvalidDataException($"A future record in '{partName}' is truncated.");
            uint value = BitConverter.ToUInt32(payload, offset);
            offset += 4;
            return value;
        }

        #region Markup

        internal static OfficeXmlNode Append2010(OfficeXmlNode parent, string name) => parent.Append(parent.CreateElement(Excel2010, name, "x14"));

        /// <summary>Adds a formula or range list, the text elements that Excel 2010 markup uses in place of attributes.</summary>
        internal static void AppendText(OfficeXmlNode parent, string name, string text) =>
            parent.Append(parent.CreateElement(ExcelSheet.ExcelFormulaNamespace, name, "xm")).SetInnerText(text);

        internal static string? ReadText(OfficeXmlNode parent, string name) {
            OfficeXmlNode text = parent.Child(ExcelSheet.ExcelFormulaNamespace, name);
            return text.Exists ? text.InnerText : null;
        }

        internal static List<OfficeXmlNode> Children(OfficeXmlNode parent, string name, string namespaceUri = Excel2010) =>
            parent.Children().ToList().Where(child => child.Is(namespaceUri, name)).ToList();

        /// <summary>The collections named <paramref name="name"/> in the worksheet's extensions.</summary>
        internal static IEnumerable<OfficeXmlNode> Groups(OfficeXmlNode extensions, string name) =>
            extensions.Children(OfficeXmlNamespaces.SpreadsheetML, "ext").ToList().SelectMany(extension => Children(extension, name));

        /// <summary>Whether a worksheet still has the collections it was loaded with.</summary>
        internal static bool Matches(OfficeXmlNode worksheet, OfficeXmlNode sourceExtensions, string name) {
            OfficeXmlNode[] actual = Groups(XlsbWorksheetMarkup.Child(worksheet, "extLst"), name).ToArray(), expected = Groups(sourceExtensions, name).ToArray();
            return actual.Length == expected.Length && actual.Zip(expected, XlsbProjectionXmlComparer.SameContent).All(static same => same);
        }

        #endregion
    }
}

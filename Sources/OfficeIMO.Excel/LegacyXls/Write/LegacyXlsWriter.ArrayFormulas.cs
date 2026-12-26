using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write;

internal static partial class LegacyXlsWriter {
        private sealed class LegacyXlsArrayFormulaTable {
            private readonly List<LegacyXlsArrayFormulaDefinition> _definitions;

            private LegacyXlsArrayFormulaTable(List<LegacyXlsArrayFormulaDefinition> definitions) {
                _definitions = definitions;
            }

            /// <summary>Collects the sheet's array formulas and data tables. One BIFF8 can't hold is left out, so its cells keep their cached results.</summary>
            internal static LegacyXlsArrayFormulaTable Create(OfficeXmlNode sheetData, ExcelSheet sheet, int sheetIndex, LegacyXlsFormulaNameIndex formulaNameIndex) {
                var definitions = new List<LegacyXlsArrayFormulaDefinition>();
                if (!HasArrayFormula(sheetData)) {
                    return new LegacyXlsArrayFormulaTable(definitions);
                }

                Dictionary<ulong, OfficeXmlNode> cellsByAddress = BuildCellAddressMap(sheetData);
                foreach (KeyValuePair<ulong, OfficeXmlNode> entry in cellsByAddress) {
                    OfficeXmlNode cell = entry.Value;
                    OfficeXmlNode formula = cell.Child(ViewNamespace, "f");
                    bool dataTable = formula.Attribute("t") == "dataTable";
                    if (!dataTable && formula.Attribute("t") != "array") {
                        continue;
                    }

                    string kind = dataTable ? "data table" : "array formula";
                    DecodeCellKey(entry.Key, out ushort anchorRow, out ushort anchorColumn);
                    if (!TryParseFormulaRange(formula.Attribute("ref"), out ushort firstRow, out ushort firstColumn, out ushort lastRow, out ushort lastColumn)
                        || anchorRow < firstRow
                        || anchorRow > lastRow
                        || anchorColumn < firstColumn
                        || anchorColumn > lastColumn) {
                        OmitOrRefuse(LegacyXlsWritePreflight.Codes.Formula, sheet, $"Native XLS saving does not support {kind} range '{formula.Attribute("ref")}' at {ToA1Address(anchorRow, anchorColumn)}. Save as .xlsx or remove this formula before saving as .xls.");
                        continue;
                    }

                    if (dataTable) {
                        if (!TryBuildDataTablePayload(formula, firstRow, firstColumn, lastRow, lastColumn, out byte[] tablePayload)) {
                            OmitOrRefuse(LegacyXlsWritePreflight.Codes.Formula, sheet, $"Native XLS saving does not support the input cells of the data table at {ToA1Address(anchorRow, anchorColumn)}. Save as .xlsx or remove the data table before saving as .xls.", ToA1Address(anchorRow, anchorColumn));
                            continue;
                        }

                        AddDefinition(new LegacyXlsArrayFormulaDefinition(anchorRow, anchorColumn, firstRow, firstColumn, lastRow, lastColumn, tablePayload, isDataTable: true));
                        continue;
                    }

                    string formulaText = ReadCellScalarText(formula);
                    if (!LegacyXlsFormulaEncoder.TryEncodeFormulaRecord(formulaText, formulaNameIndex, sheetIndex, out byte[] formulaTokens, out byte[] formulaExtraData, out string? reason)) {
                        OmitOrRefuse(LegacyXlsWritePreflight.Codes.Formula, sheet, $"Native XLS saving does not yet support array formula '{formulaText}' at {ToA1Address(anchorRow, anchorColumn)}: {reason} Save as .xlsx or remove this formula before saving as .xls.");
                        continue;
                    }

                    if (!ExcelNativeFormulaOperandTypes.TryApply(formulaTokens, binary12: false, ExcelNativeFormulaOperandTypes.Array, out reason)) {
                        OmitOrRefuse(LegacyXlsWritePreflight.Codes.Formula, sheet, $"Native XLS saving does not yet support array formula '{formulaText}' at {ToA1Address(anchorRow, anchorColumn)}: {reason}");
                        continue;
                    }
                    EnsureSupportedArrayFormulaPayloadLength(formulaTokens, formulaExtraData, ToA1Address(anchorRow, anchorColumn));
                    AddDefinition(new LegacyXlsArrayFormulaDefinition(
                        anchorRow,
                        anchorColumn,
                        firstRow,
                        firstColumn,
                        lastRow,
                        lastColumn,
                        BuildArrayFormulaPayload(firstRow, firstColumn, lastRow, lastColumn, formulaTokens, formulaExtraData),
                        isDataTable: false));
                }

                return new LegacyXlsArrayFormulaTable(definitions);

                void AddDefinition(LegacyXlsArrayFormulaDefinition definition) {
                    if (UnsupportedArrayFormulaCells(cellsByAddress, definition) is string unsupported) {
                        OmitOrRefuse(LegacyXlsWritePreflight.Codes.Formula, sheet, unsupported);
                    } else {
                        definitions.Add(definition);
                    }
                }
            }

            /// <summary>Builds the Table record of a data table ([MS-XLS] 2.4.313). A deleted input cell has row and column -1.</summary>
            private static bool TryBuildDataTablePayload(OfficeXmlNode formula, ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn, out byte[] payload) {
                payload = new byte[16];
                WriteUInt16(payload, 0, firstRow);
                WriteUInt16(payload, 2, lastRow);
                payload[4] = (byte)firstColumn;
                payload[5] = (byte)lastColumn;
                bool twoInputs = ExcelGridFormula.ReadBoolean(formula, "dt2D") == true;
                int flags = (ExcelGridFormula.ReadBoolean(formula, "ca") == true ? 0x0001 : 0)
                    | (twoInputs || ExcelGridFormula.ReadBoolean(formula, "dtr") == true ? 0x0004 : 0)
                    | (twoInputs ? 0x0008 : 0);
                if (!TryWriteInputCell(payload, 8, "r1", "del1", 0x0010) || twoInputs && !TryWriteInputCell(payload, 12, "r2", "del2", 0x0020)) {
                    return false;
                }

                WriteUInt16(payload, 6, (ushort)flags);
                return true;

                bool TryWriteInputCell(byte[] record, int offset, string cellAttribute, string deletedAttribute, int deletedFlag) {
                    ushort row = ushort.MaxValue, column = ushort.MaxValue;
                    if (ExcelGridFormula.ReadBoolean(formula, deletedAttribute) == true) {
                        flags |= deletedFlag;
                    } else if (!TryParseFormulaRange(formula.Attribute(cellAttribute), out row, out column, out ushort inputLastRow, out ushort inputLastColumn)
                        || row != inputLastRow || column != inputLastColumn) {
                        return false;
                    }

                    WriteUInt16(record, offset, row);
                    WriteUInt16(record, offset + 2, column);
                    return true;
                }
            }

            internal bool TryGetDefinition(ushort row, ushort column, out LegacyXlsArrayFormulaDefinition definition) {
                foreach (LegacyXlsArrayFormulaDefinition candidate in _definitions) {
                    if (candidate.Contains(row, column)) {
                        definition = candidate;
                        return true;
                    }
                }

                definition = default;
                return false;
            }

            private static bool HasArrayFormula(OfficeXmlNode sheetData) {
                foreach (OfficeXmlNode row in sheetData.Children(ViewNamespace, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(ViewNamespace, "c")) {
                        if (cell.Child(ViewNamespace, "f").Attribute("t") is "array" or "dataTable") {
                            return true;
                        }
                    }
                }
                return false;
            }

            private static Dictionary<ulong, OfficeXmlNode> BuildCellAddressMap(OfficeXmlNode sheetData) {
                var cells = new Dictionary<ulong, OfficeXmlNode>();
                foreach (OfficeXmlNode row in sheetData.Children(ViewNamespace, "row")) {
                    uint rowIndex = row.UInt32Attribute("r") ?? 0U;
                    int sequentialColumn = 1;
                    foreach (OfficeXmlNode cell in row.Children(ViewNamespace, "c")) {
                        uint effectiveRow = rowIndex;
                        int effectiveColumn = sequentialColumn;
                        if (!string.IsNullOrEmpty(cell.Attribute("r"))) {
                            ParseCellReference(cell.Attribute("r")!, out effectiveRow, out effectiveColumn);
                        }

                        if (effectiveRow > 0 && effectiveColumn > 0 && effectiveRow <= 65536U && effectiveColumn <= 256) {
                            cells[EncodeCellKey(checked((ushort)(effectiveRow - 1U)), checked((ushort)(effectiveColumn - 1)))] = cell;
                        }

                        sequentialColumn = effectiveColumn + 1;
                    }
                }

                return cells;
            }

            private static string? UnsupportedArrayFormulaCells(IReadOnlyDictionary<ulong, OfficeXmlNode> cellsByAddress, LegacyXlsArrayFormulaDefinition definition) {
                for (int row = definition.FirstRow; row <= definition.LastRow; row++) {
                    for (int column = definition.FirstColumn; column <= definition.LastColumn; column++) {
                        ushort currentRow = checked((ushort)row);
                        ushort currentColumn = checked((ushort)column);
                        if (!cellsByAddress.TryGetValue(EncodeCellKey(currentRow, currentColumn), out OfficeXmlNode cell)) {
                            return $"Native XLS saving requires every member of {definition.Kind} range {definition.Range}. Missing cell at {ToA1Address(currentRow, currentColumn)}.";
                        }

                        if ((currentRow != definition.AnchorRow || currentColumn != definition.AnchorColumn) && cell.Child(ViewNamespace, "f").Exists) {
                            return $"Native XLS saving does not support non-anchor formulas inside {definition.Kind} range {definition.Range}. Remove the formula at {ToA1Address(currentRow, currentColumn)} or save as .xlsx.";
                        }
                    }
                }
                return null;
            }

            private static ulong EncodeCellKey(ushort row, ushort column) {
                return ((ulong)row << 16) | column;
            }

            private static void DecodeCellKey(ulong key, out ushort row, out ushort column) {
                row = (ushort)(key >> 16);
                column = (ushort)(key & 0xffff);
            }
        }

        private readonly struct LegacyXlsArrayFormulaDefinition {
            internal LegacyXlsArrayFormulaDefinition(ushort anchorRow, ushort anchorColumn, ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn, byte[] payload, bool isDataTable) {
                IsDataTable = isDataTable;
                AnchorRow = anchorRow;
                AnchorColumn = anchorColumn;
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
                Payload = payload;
            }

            internal bool IsDataTable { get; }

            internal string Kind => IsDataTable ? "data table" : "array formula";

            internal ushort AnchorRow { get; }

            internal ushort AnchorColumn { get; }

            internal ushort FirstRow { get; }

            internal ushort FirstColumn { get; }

            internal ushort LastRow { get; }

            internal ushort LastColumn { get; }

            internal byte[] Payload { get; }

            internal string Range => ToA1Address(FirstRow, FirstColumn) + ":" + ToA1Address(LastRow, LastColumn);

            internal bool Contains(ushort row, ushort column) {
                return row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;
            }
        }
}

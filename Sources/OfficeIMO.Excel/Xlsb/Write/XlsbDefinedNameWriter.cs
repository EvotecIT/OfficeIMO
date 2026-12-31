using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Validates and writes common workbook defined names and their self references.</summary>
    internal static class XlsbDefinedNameWriter {
        private const int BrtName = 39;
        private const int BrtBeginExternals = 353;
        private const int BrtEndExternals = 354;
        private const int BrtSupBookSrc = 355;
        private const int BrtSupSelf = 357;
        private const int BrtExternSheet = 362;

        /// <summary>The names of a workbook, in the order of their records, with the scope as an index into <paramref name="sheets"/>.</summary>
        internal static IReadOnlyList<XlsbDefinedNameSource> Read(OfficeXmlNode workbook, IReadOnlyList<ExcelSheet> sheets) {
            var names = new List<XlsbDefinedNameSource>();
            var workbookSheets = new List<string>();
            foreach (OfficeXmlNode sheet in XlsbWorkbookMarkup.Child(workbook, "sheets").Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) {
                workbookSheets.Add(sheet.Attribute("name") ?? string.Empty);
            }
            foreach (OfficeXmlNode node in XlsbDefinedNameProjector.Names(XlsbWorkbookMarkup.Child(workbook, XlsbDefinedNameProjector.CollectionName))) {
                string name = node.Attribute("name") ?? string.Empty;
                uint scope = uint.MaxValue;
                if (XlsbWorkbookMarkup.ReadUInt32(node, "localSheetId") is uint position) {
                    // The scope counts every sheet of the workbook, chart sheets included.
                    int index = position < workbookSheets.Count ? SheetNameLookup.IndexOf(sheets, workbookSheets[(int)position], static sheet => sheet.Name) : -1;
                    if (index < 0) {
                        // Excel removes every name of a workbook that has one for a chart sheet.
                        // The filter range of such a sheet, or of one that isn't there, has nothing to describe.
                        if (!IsFilterDatabaseName(name)) XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.DefinedName, null, $"Defined name '{name}' belongs to a chart sheet or a sheet that isn't there, which Excel doesn't accept.");
                        continue;
                    }
                    scope = (uint)index;
                }
                names.Add(new XlsbDefinedNameSource(node, name, scope));
            }
            return names;
        }

        internal static void ValidateCollection(OfficeXmlNode definedNames) {
            foreach (OfficeXmlNode child in definedNames.Children()) {
                if (!child.Is(OfficeXmlNamespaces.SpreadsheetML, XlsbDefinedNameProjector.ElementName)) {
                    throw new NotSupportedException("Native XLSB generation supports only definedName children in the definedNames collection.");
                }
            }
            ThrowIfUnsupportedAttribute(XlsbWorkbookMarkup.UnsupportedAttribute(definedNames, Array.Empty<string>()));
        }

        /// <summary>Checks that one name can be written; formulas is a context that no record order depends on.</summary>
        internal static void Validate(XlsbDefinedNameSource name, IReadOnlyList<ExcelSheet> sheets, XlsbNewWorkbookFormulaContext formulas) =>
            CreateRecord(name, sheets, formulas, NewSheetReference);

        /// <summary>Encodes the BrtName payload of one name for a loaded workbook.</summary>
        /// <param name="name">The name, scoped to an index into <paramref name="sheets"/>.</param>
        /// <param name="sheets">The worksheets of the workbook.</param>
        /// <param name="formulas">Encodes a name that is an expression.</param>
        /// <param name="sheetReference">The self-reference table entry of a worksheet.</param>
        /// <param name="scope">The scope to write, a position among all sheets.</param>
        internal static byte[] CreateNamePayload(XlsbDefinedNameSource name, IReadOnlyList<ExcelSheet> sheets, IXlsbFormulaEncodingContext formulas,
            Func<int, ushort> sheetReference, uint scope) {
            XlsbDefinedNameRecord record = CreateRecord(name, sheets, formulas, sheetReference);
            return CreateNamePayload(record.WithScope(scope));
        }

        internal static byte[] CreateFutureFunctionPayload(string name) => CreateNamePayload(XlsbDefinedNameRecord.FutureFunction(name));

        internal static byte[] CreateDeclaredPayload((string Name, bool Undefined) item) => CreateNamePayload(XlsbDefinedNameRecord.Declared(item));

        // A new workbook's self-reference table starts with the workbook and #REF! entries.
        private static ushort NewSheetReference(int sheet) => checked((ushort)(sheet + 2));

        /// <summary>
        /// The number of BrtName records written before the future-function names that formulas add: one per
        /// defined name, then one _FilterDatabase name per AutoFilter worksheet that has none.
        /// </summary>
        internal static int CountPlannedRecords(IReadOnlyList<XlsbDefinedNameSource> names, IReadOnlyList<ExcelSheet> sheets) =>
            names.Count + MissingFilterRanges(names, sheets).Count();

        internal static void Write(Stream output, IReadOnlyList<ExcelSheet> sheets, XlsbNewWorkbookFormulaContext formulas, XlsbTabOrder tabs) {
            ArgumentNullException.ThrowIfNull(output);
            IReadOnlyList<XlsbDefinedNameRecord> records = CreateRecords(sheets, formulas);
            if (records.Count == 0 && !formulas.UsesExternalSheets && formulas.ExternalLinkIds.Count == 0) return;

            XlsbRecordWriter.Write(output, BrtBeginExternals);
            XlsbRecordWriter.Write(output, BrtSupSelf);
            foreach (string id in formulas.ExternalLinkIds) {
                using var link = new MemoryStream();
                WriteWideString(link, id);
                XlsbRecordWriter.Write(output, BrtSupBookSrc, link.ToArray());
            }
            XlsbRecordWriter.Write(output, BrtExternSheet, CreateExternalSheetPayload(
                Enumerable.Range(0, sheets.Count).Select(sheet => (0, tabs.Position(sheet), tabs.Position(sheet)))
                    .Concat(formulas.SheetRanges.Select(range => range.Link == 0 ? (0, tabs.Position(range.First), tabs.Position(range.Last)) : range)).ToArray()));
            XlsbRecordWriter.Write(output, BrtEndExternals);
            foreach (XlsbDefinedNameRecord record in records) {
                XlsbRecordWriter.Write(output, BrtName, CreateNamePayload(record.LocalSheetIndex == uint.MaxValue ? record
                    : record.WithScope((uint)tabs.Position((int)record.LocalSheetIndex))));
            }
        }

        /// <summary>Writes the sheet references and function names that streamed formulas use, in the order they were first used.</summary>
        internal static void WriteStreaming(Stream output, IReadOnlyList<string> sheetNames, ExcelStreamingFormulaReferences references) {
            if (!references.HasReferences && references.FutureFunctions.Count == 0) return;
            XlsbRecordWriter.Write(output, BrtBeginExternals);
            XlsbRecordWriter.Write(output, BrtSupSelf);
            // XLSB has the Analysis ToolPak functions built in, so every reference is to sheets.
            XlsbRecordWriter.Write(output, BrtExternSheet, CreateExternalSheetPayload(
                references.Resolve(sheetNames).Select(static sheets => (0, sheets!.Value.First, sheets.Value.Last)).ToArray()));
            XlsbRecordWriter.Write(output, BrtEndExternals);
            foreach (string function in references.FutureFunctions) XlsbRecordWriter.Write(output, BrtName, CreateFutureFunctionPayload(function));
        }

        private static IReadOnlyList<XlsbDefinedNameRecord> CreateRecords(IReadOnlyList<ExcelSheet> sheets, XlsbNewWorkbookFormulaContext formulas) {
            ArgumentNullException.ThrowIfNull(sheets);
            var records = formulas.Names.Select(name => CreateRecord(name, sheets, formulas, NewSheetReference)).ToList();
            AppendAutoFilterDefinedNames(records, formulas.Names, sheets);
            // Formulas encoded so far (worksheets, then the names above) reserved these indexes after the planned names.
            records.AddRange(formulas.DeclaredNames.Select(XlsbDefinedNameRecord.Declared));
            return records;
        }

        private static XlsbDefinedNameRecord CreateRecord(XlsbDefinedNameSource source, IReadOnlyList<ExcelSheet> sheets, IXlsbFormulaEncodingContext formulas,
            Func<int, ushort> sheetReference) {
            OfficeXmlNode definedName = source.Node;
            string openXmlName = source.Name;
            uint localSheetIndex = source.Scope;
            if (localSheetIndex == uint.MaxValue && IsPlaceholder(definedName)) {
                return XlsbDefinedNameRecord.FutureFunction(openXmlName);
            }
            ThrowIfUnsupportedAttribute(XlsbDefinedNameProjector.UnsupportedAttribute(definedName));
            if (definedName.FirstChild.Exists) {
                throw new NotSupportedException("Native XLSB generation does not support child content in defined names.");
            }
            if (string.IsNullOrWhiteSpace(openXmlName) || openXmlName.Length > 255) {
                throw new NotSupportedException("Native XLSB generation requires defined names between 1 and 255 characters.");
            }

            string? comment = definedName.Attribute("comment");
            if (comment != null && comment.Length >= 256) {
                throw new NotSupportedException($"Defined name '{openXmlName}' has a comment longer than the XLSB limit of 255 characters.");
            }
            string formulaText = definedName.InnerText;
            if (XlsbFutureFunctions.TryGetName(openXmlName, out string futureFunction)) {
                if (localSheetIndex != uint.MaxValue || !string.IsNullOrEmpty(comment)
                    || !string.Equals(formulaText.Trim().TrimStart('='), XlsbFutureFunctions.NameFormulaText, StringComparison.Ordinal)) {
                    throw new NotSupportedException($"Native XLSB generation writes future-function name '{openXmlName}' only as a workbook-scoped {XlsbFutureFunctions.NameFormulaText} name without a comment.");
                }
                return XlsbDefinedNameRecord.FutureFunction(futureFunction);
            }
            byte[] formulaExtra = Array.Empty<byte>();
            if (!TryEncodeReferenceFormula(
                formulaText,
                localSheetIndex,
                sheets,
                sheetReference,
                out byte[]? formulaTokens,
                out string? reason,
                keepRelative: !openXmlName.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                && !TryEncodeExpressionFormula(formulaText, localSheetIndex, sheets, formulas, out formulaTokens, out formulaExtra, ref reason)) {
                throw new NotSupportedException($"Native XLSB generation cannot write defined name '{openXmlName}': {reason?.TrimEnd('.')}.");
            }

            bool builtIn = TryMapBuiltInName(openXmlName, out string recordName);
            if (!builtIn && openXmlName.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) {
                throw new NotSupportedException($"Native XLSB generation does not yet support built-in defined name '{openXmlName}'.");
            }
            uint flags = (XlsbWorkbookMarkup.ReadBoolean(definedName, "hidden") == true ? 0x00000001U : 0U)
                | (builtIn ? 0x00000020U : 0U)
                // Excel sets this flag (fCalcExp) on the names of slicer and timeline caches, which are the error #N/A.
                | (formulaTokens is { Length: 2 } && formulaTokens[0] == 0x1C && formulaTokens[1] == 0x2A ? 0x00000010U : 0U);
            return new XlsbDefinedNameRecord(flags, localSheetIndex, recordName, formulaTokens!, formulaExtra, comment);
        }

        /// <summary>
        /// Whether a name only declares a parameter or an undefined function, the way Excel writes it: hidden="1" xlm="1" and the formula #NAME?.
        /// Any other name with such a spelling is an ordinary one.
        /// </summary>
        private static bool IsPlaceholder(OfficeXmlNode name) =>
            name.Attribute("name") is string text && XlsbFutureFunctions.IsDeclaredName(text)
            && XlsbWorkbookMarkup.UnsupportedAttribute(name, PlaceholderAttributes) == null
            && XlsbWorkbookMarkup.ReadBoolean(name, "hidden") == true && XlsbWorkbookMarkup.ReadBoolean(name, "xlm") == true
            && !name.FirstChild.Exists && string.Equals(name.InnerText.Trim(), XlsbFutureFunctions.NameFormulaText, StringComparison.Ordinal);

        private static readonly string[] PlaceholderAttributes = { "name", "hidden", "xlm" };

        internal static bool IsFilterDatabaseName(string? name) =>
            string.Equals(name, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase);

        /// <summary>Encodes a defined name that is an expression rather than a reference list, for example an array constant.</summary>
        private static bool TryEncodeExpressionFormula(
            string formulaText,
            uint localSheetIndex,
            IReadOnlyList<ExcelSheet> sheets,
            IXlsbFormulaEncodingContext formulas,
            out byte[]? formulaTokens,
            out byte[] formulaExtra,
            ref string? reason) {
            formulaTokens = null;
            formulaExtra = Array.Empty<byte>();
            string text = formulaText.Trim();
            if (text.StartsWith("=", StringComparison.Ordinal)) text = text.Substring(1);
            if (text.Length == 0) return false;
            string scopeSheet = localSheetIndex == uint.MaxValue ? string.Empty : sheets[checked((int)localSheetIndex)].Name;
            if (!formulas.TryEncode(text, scopeSheet, out byte[] payload, out string? expressionReason,
                    resultClass: ExcelNativeFormulaOperandTypes.Reference)) {
                reason = expressionReason ?? reason;
                return false;
            }
            // CellParsedFormula without grbit: cce, rgce, cb, rgcb, the NameParsedFormula layout (2.5.98.12).
            int tokenCount = checked((int)(payload[2] | payload[3] << 8 | payload[4] << 16 | payload[5] << 24));
            byte[] tokens = new byte[tokenCount];
            Buffer.BlockCopy(payload, 6, tokens, 0, tokenCount);
            byte[] extra = new byte[payload.Length - 10 - tokenCount];
            Buffer.BlockCopy(payload, 10 + tokenCount, extra, 0, extra.Length);
            bool relative = false;
            XlsbFormulaTokenScanner.Visit(tokens, 0, tokens.Length, (offset, token, operand) => {
                if (token >= 0x20 && (token & 0x1F) is 0x04 or 0x05 or 0x0C or 0x0D) relative = true;
            });
            if (relative) {
                reason = "its expression refers to cells without a sheet name; qualify each reference with its sheet";
                return false;
            }
            formulaTokens = tokens;
            formulaExtra = extra;
            return true;
        }

        /// <summary>The worksheets with an AutoFilter whose _FilterDatabase name the workbook lacks, and the filtered range.</summary>
        private static IEnumerable<(int Sheet, XlsbCellRange Range)> MissingFilterRanges(IReadOnlyList<XlsbDefinedNameSource> names, IReadOnlyList<ExcelSheet> sheets) {
            for (int index = 0; index < sheets.Count; index++) {
                OfficeXmlNode autoFilter = AutoFilter(sheets[index]);
                if (autoFilter.IsNone || names.Any(name => name.Scope == (uint)index && IsFilterDatabaseName(name.Name))) continue;
                // The AutoFilter writer answers for a range it can't read.
                if (XlsbWorksheetAutoFilterWriter.TryGetRange(autoFilter.Attribute("ref"), out XlsbCellRange? range) && range != null) yield return (index, range);
            }
        }

        private static void AppendAutoFilterDefinedNames(List<XlsbDefinedNameRecord> records, IReadOnlyList<XlsbDefinedNameSource> names, IReadOnlyList<ExcelSheet> sheets) {
            foreach ((int sheet, XlsbCellRange range) in MissingFilterRanges(names, sheets)) {
                string formula = "'" + sheets[sheet].Name.Replace("'", "''") + "'!" + range.ToA1Reference();
                if (!TryEncodeReferenceFormula(formula, (uint)sheet, sheets, NewSheetReference, out byte[]? formulaTokens, out string? reason)) {
                    throw new NotSupportedException($"Native XLSB generation cannot create the AutoFilter defined name on worksheet '{sheets[sheet].Name}': {reason}.");
                }
                records.Add(new XlsbDefinedNameRecord(0x00000021U, (uint)sheet, "_FilterDatabase", formulaTokens!, Array.Empty<byte>(), comment: null));
            }
        }

        private static bool TryEncodeReferenceFormula(
            string formulaText,
            uint localSheetIndex,
            IReadOnlyList<ExcelSheet> sheets,
            Func<int, ushort> sheetReference,
            out byte[]? formulaTokens,
            out string? reason,
            bool keepRelative = false) {
            formulaTokens = null;
            reason = null;
            string normalized = formulaText.Trim();
            if (normalized.StartsWith("=", StringComparison.Ordinal)) normalized = normalized.Substring(1).Trim();
            if (normalized.Length == 0) {
                reason = "its formula is empty";
                return false;
            }
            if (!TrySplitReferences(normalized, out IReadOnlyList<string>? references)) {
                reason = "its reference union is malformed";
                return false;
            }

            using var output = new MemoryStream();
            for (int index = 0; index < references!.Count; index++) {
                if (!TryParseReference(references[index], localSheetIndex, sheets, out int sheetIndex, out ReferenceBounds bounds, out reason)) {
                    return false;
                }
                if (sheetIndex > ushort.MaxValue - 2) {
                    reason = "it refers to a sheet beyond the XLSB external-sheet index limit";
                    return false;
                }

                ushort externalSheetIndex = sheetReference(sheetIndex);
                (int first, int last) = keepRelative && ExcelReference.TryParse(references[index], out ExcelReference? parsed)
                    ? RelativeBits(parsed!) : (0, 0);
                WriteReferenceToken(output, externalSheetIndex, bounds, first, last);
                if (index > 0) output.WriteByte(0x10); // PtgUnion
            }
            if (output.Length == 0 || output.Length > 16_384) {
                reason = "its encoded formula exceeds XLSB limits";
                return false;
            }
            formulaTokens = output.ToArray();
            return true;
        }

        private static bool TrySplitReferences(string text, out IReadOnlyList<string>? references) {
            var result = new List<string>();
            int start = 0;
            bool quoted = false;
            for (int index = 0; index < text.Length; index++) {
                if (text[index] == '\'') {
                    if (quoted && index + 1 < text.Length && text[index + 1] == '\'') {
                        index++;
                        continue;
                    }
                    quoted = !quoted;
                } else if (text[index] == ',' && !quoted) {
                    string part = text.Substring(start, index - start).Trim();
                    if (part.Length == 0) {
                        references = null;
                        return false;
                    }
                    result.Add(part);
                    start = index + 1;
                }
            }
            if (quoted) {
                references = null;
                return false;
            }
            string finalPart = text.Substring(start).Trim();
            if (finalPart.Length == 0) {
                references = null;
                return false;
            }
            result.Add(finalPart);
            references = result;
            return true;
        }

        private static bool TryParseReference(
            string reference,
            uint localSheetIndex,
            IReadOnlyList<ExcelSheet> sheets,
            out int sheetIndex,
            out ReferenceBounds bounds,
            out string? reason) {
            sheetIndex = -1;
            bounds = default;
            reason = null;
            string localReference;
            if (SheetNameLookup.TryParseSheetQualifiedReference(
                reference,
                out string sheetName,
                out string parsedReference,
                allowExternalWorkbookReferences: false)) {
                sheetIndex = SheetNameLookup.IndexOf(sheets, sheetName, static sheet => sheet.Name);
                if (sheetIndex < 0) {
                    reason = "it refers to a sheet outside the workbook";
                    return false;
                }
                localReference = parsedReference;
            } else if (localSheetIndex != uint.MaxValue) {
                sheetIndex = checked((int)localSheetIndex);
                localReference = reference;
            } else {
                reason = "only internal sheet-qualified cell, range, print-area, and print-title references are supported";
                return false;
            }

            return TryParseLocalReference(localReference, out bounds, out reason);
        }

        private static bool TryParseLocalReference(string reference, out ReferenceBounds bounds, out string? reason) {
            bounds = default;
            reason = null;
            string normalized = reference.Replace("$", string.Empty).Trim();
            if (ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return TryCreateBounds(firstRow, firstColumn, lastRow, lastColumn, out bounds, out reason);
            }
            (int row, int column) = ExcelA1.ParseCellRef(normalized);
            if (row > 0 && column > 0) {
                return TryCreateBounds(row, column, row, column, out bounds, out reason);
            }

            string[] parts = normalized.Split(':');
            if (parts.Length == 2
                && int.TryParse(parts[0], out firstRow)
                && int.TryParse(parts[1], out lastRow)) {
                return TryCreateBounds(firstRow, 1, lastRow, 16_384, out bounds, out reason);
            }
            if (parts.Length == 2) {
                firstColumn = ExcelA1.ColumnLettersToIndex(parts[0]);
                lastColumn = ExcelA1.ColumnLettersToIndex(parts[1]);
                if (firstColumn > 0 && lastColumn > 0) {
                    return TryCreateBounds(1, firstColumn, 1_048_576, lastColumn, out bounds, out reason);
                }
            }

            reason = "its formula is outside the supported internal-reference subset";
            return false;
        }

        private static bool TryCreateBounds(
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            out ReferenceBounds bounds,
            out string? reason) {
            bounds = default;
            reason = null;
            if (firstRow > lastRow) (firstRow, lastRow) = (lastRow, firstRow);
            if (firstColumn > lastColumn) (firstColumn, lastColumn) = (lastColumn, firstColumn);
            if (firstRow < 1 || lastRow > 1_048_576 || firstColumn < 1 || lastColumn > 16_384) {
                reason = "its range is outside XLSB worksheet limits";
                return false;
            }
            bounds = new ReferenceBounds(firstRow - 1, firstColumn - 1, lastRow - 1, lastColumn - 1);
            return true;
        }

        /// <summary>The relative flags of the first and last corner, which follow their coordinate when the corners were written in another order.</summary>
        private static (int First, int Last) RelativeBits(ExcelReference reference) {
            ExcelReferencePoint start = reference.Start, end = reference.End;
            bool swapColumns = start.Column > end.Column, swapRows = start.Row > end.Row;
            return (Bits(swapColumns ? end : start, swapRows ? end : start), Bits(swapColumns ? start : end, swapRows ? start : end));

            // Whole columns have no row to be relative, and whole rows no column.
            int Bits(ExcelReferencePoint column, ExcelReferencePoint row) =>
                (column.ColumnAbsolute || reference.Kind == ExcelReferenceKind.WholeRow ? 0 : 0x4000)
                | (row.RowAbsolute || reference.Kind == ExcelReferenceKind.WholeColumn ? 0 : 0x8000);
        }

        private static void WriteReferenceToken(Stream output, ushort externalSheetIndex, ReferenceBounds bounds, int firstRelative, int lastRelative) {
            // $A$1:A1 grows with the cell that uses the name, so it stays a range.
            if (bounds.IsSingleCell && firstRelative == lastRelative) {
                output.WriteByte(0x3A); // PtgRef3dV
                WriteUInt16(output, externalSheetIndex);
                WriteUInt32(output, checked((uint)bounds.FirstRow));
                WriteUInt16(output, checked((ushort)(bounds.FirstColumn | firstRelative)));
                return;
            }

            output.WriteByte(0x3B); // PtgArea3dV
            WriteUInt16(output, externalSheetIndex);
            WriteUInt32(output, checked((uint)bounds.FirstRow));
            WriteUInt32(output, checked((uint)bounds.LastRow));
            WriteUInt16(output, checked((ushort)(bounds.FirstColumn | firstRelative)));
            WriteUInt16(output, checked((ushort)(bounds.LastColumn | lastRelative)));
        }

        private static byte[] CreateNamePayload(XlsbDefinedNameRecord record) {
            using var output = new MemoryStream(32 + record.Name.Length * 2 + record.FormulaTokens.Length);
            WriteUInt32(output, record.Flags);
            output.WriteByte(0); // chKey
            WriteUInt32(output, record.LocalSheetIndex);
            WriteWideString(output, record.Name);
            WriteUInt32(output, checked((uint)record.FormulaTokens.Length));
            output.Write(record.FormulaTokens, 0, record.FormulaTokens.Length);
            WriteUInt32(output, checked((uint)record.FormulaExtra.Length));
            output.Write(record.FormulaExtra, 0, record.FormulaExtra.Length);
            WriteNullableWideString(output, record.Comment);
            if ((record.Flags & 0x00000008U) != 0) {
                // fProc names carry unusedstring1, description, helpTopic and unusedstring2.
                for (int index = 0; index < 4; index++) WriteNullableWideString(output, null);
            }
            return output.ToArray();
        }

        private static byte[] CreateExternalSheetPayload(IReadOnlyList<(int Link, int First, int Last)> sheetRanges) {
            using var output = new MemoryStream(28 + sheetRanges.Count * 12);
            WriteUInt32(output, checked((uint)sheetRanges.Count + 2U));
            WriteExternalSheetReference(output, -2); // workbook-level reference
            WriteExternalSheetReference(output, -1); // #REF! reference
            foreach ((int link, int first, int last) in sheetRanges) {
                WriteExternalSheetReference(output, first, last, link);
            }
            return output.ToArray();
        }

        private static void WriteExternalSheetReference(Stream output, int sheetIndex) =>
            WriteExternalSheetReference(output, sheetIndex, sheetIndex);

        private static void WriteExternalSheetReference(Stream output, int firstSheetIndex, int lastSheetIndex, int link = 0) {
            WriteUInt32(output, checked((uint)link)); // supporting link 0 is BrtSupSelf
            WriteUInt32(output, unchecked((uint)firstSheetIndex));
            WriteUInt32(output, unchecked((uint)lastSheetIndex));
        }

        private static bool TryMapBuiltInName(string openXmlName, out string recordName) {
            if (string.Equals(openXmlName, "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase)) {
                recordName = "Print_Area";
                return true;
            }
            if (string.Equals(openXmlName, "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)) {
                recordName = "Print_Titles";
                return true;
            }
            if (string.Equals(openXmlName, "_FilterDatabase", StringComparison.OrdinalIgnoreCase)
                || string.Equals(openXmlName, "_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase)) {
                recordName = "_FilterDatabase";
                return true;
            }
            recordName = openXmlName;
            return false;
        }

        private static OfficeXmlNode AutoFilter(ExcelSheet sheet) =>
            ExcelPartRef.Worksheet(sheet).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "autoFilter");

        private static void ThrowIfUnsupportedAttribute(string? name) {
            if (name != null) {
                throw new NotSupportedException($"Native XLSB generation does not yet support defined-name attribute '{name}'.");
            }
        }

        private static void WriteWideString(Stream output, string value) {
            WriteUInt32(output, checked((uint)value.Length));
            byte[] bytes = Encoding.Unicode.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }

        private static void WriteNullableWideString(Stream output, string? value) {
            if (value == null) {
                WriteUInt32(output, uint.MaxValue);
                return;
            }
            WriteWideString(output, value);
        }

        private static void WriteUInt16(Stream output, ushort value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream output, uint value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
            output.WriteByte((byte)(value >> 16));
            output.WriteByte((byte)(value >> 24));
        }

        private readonly struct ReferenceBounds {
            internal ReferenceBounds(int firstRow, int firstColumn, int lastRow, int lastColumn) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
            }

            internal int FirstRow { get; }
            internal int FirstColumn { get; }
            internal int LastRow { get; }
            internal int LastColumn { get; }
            internal bool IsSingleCell => FirstRow == LastRow && FirstColumn == LastColumn;
        }

        private sealed class XlsbDefinedNameRecord {
            internal XlsbDefinedNameRecord(uint flags, uint localSheetIndex, string name, byte[] formulaTokens, byte[] formulaExtra, string? comment) {
                Flags = flags;
                LocalSheetIndex = localSheetIndex;
                Name = name;
                FormulaTokens = formulaTokens;
                FormulaExtra = formulaExtra;
                Comment = comment;
            }

            /// <summary>A future-function name (2.4.718), a name of LET and LAMBDA, or a function the workbook doesn't define: hidden XLM function name whose formula is a single #NAME? error.</summary>
            internal static XlsbDefinedNameRecord FutureFunction(string name) =>
                new XlsbDefinedNameRecord(XlsbFutureFunctions.FlagsOf(name), uint.MaxValue, name, new byte[] { 0x1C, 0x1D }, Array.Empty<byte>(), comment: null);

            /// <summary>The record of a name that a formula declares by using it.</summary>
            internal static XlsbDefinedNameRecord Declared((string Name, bool Undefined) item) => !item.Undefined ? FutureFunction(item.Name)
                : new XlsbDefinedNameRecord(0U, uint.MaxValue, item.Name, Array.Empty<byte>(), Array.Empty<byte>(), comment: null);

            internal XlsbDefinedNameRecord WithScope(uint scope) => new XlsbDefinedNameRecord(Flags, scope, Name, FormulaTokens, FormulaExtra, Comment);

            internal uint Flags { get; }
            internal uint LocalSheetIndex { get; }
            internal string Name { get; }
            internal byte[] FormulaTokens { get; }
            internal byte[] FormulaExtra { get; }
            internal string? Comment { get; }
        }
    }
    /// <summary>One defined name of the workbook being written; the scope is a worksheet index, or uint.MaxValue for the workbook.</summary>
    internal sealed class XlsbDefinedNameSource {
        internal XlsbDefinedNameSource(OfficeXmlNode node, string name, uint scope) {
            Node = node;
            Name = name;
            Scope = scope;
        }

        internal OfficeXmlNode Node { get; }
        internal string Name { get; }
        internal uint Scope { get; }
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Encodes worksheet data validations as a DVALS collection (MS-XLSB 2.4.55, 2.4.356, 2.5.36, 2.5.37, 2.5.98.8), and the
    /// Excel 2010 ones as a DVALS14 collection (2.4.56, 2.4.357, 2.5.58), whose formulas may refer to other sheets.
    /// </summary>
    internal static class XlsbWorksheetDataValidationWriter {
        internal const int BrtBeginDVals = 573;
        internal const int BrtEndDVals = 574;
        internal const int BrtDVal = 64;
        internal const int BrtDValList = 681;
        internal const int BrtDVal14 = 1053;
        internal const int BrtBeginDVals14 = 1054;
        internal const int BrtEndDVals14 = 1154;
        internal const string ElementName = "dataValidations";
        internal const int BrtACBegin = 37;
        internal const int BrtACEnd = 38;
        internal const int BrtUid = 3072;
        private const int MaximumValidations = 65534;
        private const int MaximumRanges = 8191;
        private const int MaximumFormulaBytes = 16384;
        private const uint MaximumWindowCoordinate = 65535;
        private const ushort OffsetFunction = 78, IndirectFunction = 148;

        // BrtDVal bit fields from the least significant bit.
        internal const uint ExplicitListFlag = 0x00000080; // the "unused" bit 7, which Excel sets for an explicit list
        internal const uint AllowBlankFlag = 0x00000100;
        internal const uint SuppressComboFlag = 0x00000200;
        internal const uint ShowInputMessageFlag = 0x00040000;
        internal const uint ShowErrorMessageFlag = 0x00080000;
        // Only in BrtDVal14: which formulas its header holds.
        internal const uint FirstFormulaFlag = 0x01000000;
        internal const uint SecondFormulaFlag = 0x02000000;

        /// <summary>valType values 0 to 7.</summary>
        internal static readonly string[] Types = {
            "none", "whole", "decimal", "list",
            "date", "time", "textLength", "custom",
        };

        /// <summary>errStyle values 0 to 2.</summary>
        internal static readonly string[] ErrorStyles = {
            "stop", "warning", "information",
        };

        /// <summary>mdImeMode values 0x00 to 0x0A.</summary>
        internal static readonly string[] ImeModes = {
            "noControl", "on", "off",
            "disabled", "hiragana", "fullKatakana",
            "halfKatakana", "fullAlpha", "halfAlpha",
            "fullHangul", "halfHangul",
        };

        /// <summary>typOperator values 0 to 7.</summary>
        internal static readonly string[] Operators = {
            "between", "notBetween", "equal",
            "notEqual", "greaterThan", "lessThan",
            "greaterThanOrEqual", "lessThanOrEqual",
        };

        private static readonly string[] CollectionAttributes = { "count", "disablePrompts", "xWindow", "yWindow" };

        private static readonly string[] ValidationAttributes = {
            "type", "errorStyle", "imeMode", "operator", "allowBlank", "showDropDown", "showInputMessage", "showErrorMessage",
            "errorTitle", "error", "promptTitle", "prompt", "sqref",
        };

        /// <summary>True for list, custom and "any value" validations, which take one formula and ignore typOperator.</summary>
        internal static bool IgnoresOperator(int valType) => valType is 0 or 3 or 7;

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            var (ordinary, extended) = Create(context);
            records.DataValidations.AddRange(ordinary);
            records.FutureRecords.AddRange(extended);
        }

        internal static (IReadOnlyList<XlsbGeneratedRecord> Ordinary, IReadOnlyList<XlsbGeneratedRecord> Extended) Create(XlsbWorksheetFeatureContext context) {
            OfficeXmlNode worksheet = context.WorksheetMarkup;
            OfficeXmlNode collection = XlsbWorksheetMarkup.Child(worksheet, ElementName);
            if (collection.Exists) CheckCollection(collection, collection.Children(OfficeXmlNamespaces.SpreadsheetML, "dataValidation").Count, context.Sheet.Name);
            OfficeXmlNode extendedCollection = default;
            foreach (OfficeXmlNode group in XlsbFutureRecord.Groups(XlsbWorksheetMarkup.Child(worksheet, "extLst"), ElementName)) {
                CheckCollection(group, XlsbFutureRecord.Children(group, "dataValidation").Count, context.Sheet.Name);
                if (extendedCollection.IsNone) extendedCollection = group;
            }

            // One rule that can't be encoded is left out alone; the others still guard their cells.
            List<XlsbGeneratedRecord> ordinary = new(), extended = new();
            foreach ((OfficeXmlNode rule, bool isExtended) in ExcelSheet.EnumerateDataValidationRules(worksheet)) {
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.DataValidation, context.Sheet, () => {
                    XlsbGeneratedRecord record = CreateValidation(context, isExtended ? ExcelSheet.ToStandardDataValidationForm(rule) : rule, isExtended);
                    (record.Type == BrtDVal ? ordinary : extended).Add(record);
                }, ExcelSheet.ReadDataValidationReferences(rule, isExtended));
            }
            if (ordinary.Count != 0) {
                ordinary.Insert(0, new XlsbGeneratedRecord(BrtBeginDVals, CreateCollection(collection.Exists ? collection : extendedCollection, ordinary.Count, context.Sheet.Name)));
                ordinary.Add(new XlsbGeneratedRecord(BrtEndDVals, Array.Empty<byte>()));
            }
            if (extended.Count != 0) {
                byte[] settings = CreateCollection(extendedCollection.Exists ? extendedCollection : collection, extended.Count, context.Sheet.Name);
                var begin = new byte[4 + settings.Length]; // behind a header without ranges or formulas
                settings.CopyTo(begin, 4);
                extended.InsertRange(0, new[] { XlsbFutureRecord.Begin2010, new XlsbGeneratedRecord(BrtBeginDVals14, begin) });
                extended.Add(new XlsbGeneratedRecord(BrtEndDVals14, Array.Empty<byte>()));
                extended.Add(XlsbFutureRecord.End);
            }
            return (ordinary, extended);
        }

        private static void CheckCollection(OfficeXmlNode collection, int rules, string sheetName) {
            if (collection.Children().Count != rules || XlsbWorkbookMarkup.UnsupportedAttribute(collection, CollectionAttributes) != null
                || ExcelBinaryMarkup.HasUnsupportedFeatureContent(collection)) {
                throw new NotSupportedException($"Native XLSB generation does not support data-validation extensions on worksheet '{sheetName}'.");
            }
        }

        /// <summary>The DVals structure (MS-XLSB 2.5.36), which both kinds of collection start with.</summary>
        private static byte[] CreateCollection(OfficeXmlNode collection, int count, string sheetName) {
            if (count > MaximumValidations) {
                throw new NotSupportedException($"Native XLSB generation supports at most {MaximumValidations} data validations on worksheet '{sheetName}'.");
            }
            uint xLeft = XlsbWorkbookMarkup.ReadUInt32(collection, "xWindow") ?? 0U;
            uint yTop = XlsbWorkbookMarkup.ReadUInt32(collection, "yWindow") ?? 0U;
            if (xLeft > MaximumWindowCoordinate || yTop > MaximumWindowCoordinate) {
                throw new NotSupportedException($"Native XLSB generation found an out-of-range data-validation prompt position on worksheet '{sheetName}'.");
            }
            using var settings = new MemoryStream(18);
            XlsbPayloadWriter.WriteUInt16(settings, XlsbWorkbookMarkup.ReadBoolean(collection, "disablePrompts") == true ? (ushort)1 : (ushort)0);
            XlsbPayloadWriter.WriteUInt32(settings, xLeft);
            XlsbPayloadWriter.WriteUInt32(settings, yTop);
            XlsbPayloadWriter.WriteUInt32(settings, 0U);
            XlsbPayloadWriter.WriteUInt32(settings, (uint)count);
            return settings.ToArray();
        }

        /// <param name="context">The worksheet.</param>
        /// <param name="item">The rule in its ordinary form.</param>
        /// <param name="extended">Whether it is an Excel 2010 rule. An ordinary one becomes such a rule when only that can hold its formulas.</param>
        private static XlsbGeneratedRecord CreateValidation(XlsbWorksheetFeatureContext context, OfficeXmlNode item, bool extended) {
            string sheetName = context.Sheet.Name;
            var firstFormulas = item.Children(OfficeXmlNamespaces.SpreadsheetML, "formula1");
            var secondFormulas = item.Children(OfficeXmlNamespaces.SpreadsheetML, "formula2");
            if (item.Children().Count != firstFormulas.Count + secondFormulas.Count
                || firstFormulas.Count > 1 || secondFormulas.Count > 1
                || item.Children().ToList().Any(ExcelBinaryMarkup.HasUnsupportedFormulaContent)
                || XlsbWorkbookMarkup.UnsupportedAttribute(item, ValidationAttributes) != null) {
                throw new NotSupportedException($"Native XLSB generation found an unsupported data-validation entry on worksheet '{sheetName}'.");
            }

            int valType = IndexOf(Types, item.Attribute("type"), 0, "type", sheetName);
            int errStyle = IndexOf(ErrorStyles, item.Attribute("errorStyle"), 0, "error style", sheetName);
            int imeMode = IndexOf(ImeModes, item.Attribute("imeMode"), 0, "IME mode", sheetName);
            int typOperator = IgnoresOperator(valType) ? 0 : IndexOf(Operators, item.Attribute("operator"), 0, "operator", sheetName);
            string? formula1 = XlsbFutureFunctions.ExpandLongText(XlsbWorksheetMarkup.Child(item, "formula1").InnerText.Trim());
            string? formula2 = XlsbWorksheetMarkup.Child(item, "formula2").InnerText;
            bool hasFormula1 = !string.IsNullOrEmpty(formula1);
            bool hasFormula2 = !string.IsNullOrEmpty(formula2);
            bool twoFormulas = !IgnoresOperator(valType) && typOperator <= 1;
            if (valType == 0 ? hasFormula1 || hasFormula2 : !hasFormula1 || hasFormula2 != twoFormulas) {
                throw new NotSupportedException($"Native XLSB generation found a data validation on worksheet '{sheetName}' whose formulas do not match its type and operator.");
            }

            // A workbook read from .xlsb keeps what its file has.
            if (valType == 3 && context.Document.SourceFormat != ExcelFileFormat.Xlsb && ExcelSheet.ReadRefusedListReason(formula1) is { } refused) {
                throw new NotSupportedException($"Worksheet '{sheetName}' has a drop-down list that Excel refuses. {refused}");
            }

            using var payload = new MemoryStream();
            bool explicitList = valType == 3 && IsStringLiteral(formula1!);
            uint flags = (uint)valType | (uint)errStyle << 4 | (uint)imeMode << 10 | (uint)typOperator << 20;
            if (explicitList) flags |= ExplicitListFlag;
            FormulaRole role = valType != 3 ? FormulaRole.Value : explicitList ? FormulaRole.ExplicitList : FormulaRole.ListSource;
            if (explicitList && XlsbFutureFunctions.TryReadTextConstant(formula1!, out string list) && list.Length > XlsbFutureFunctions.MaximumTextLength) {
                // Excel writes these in ordinary records, although SpreadsheetML has them in Excel 2010 rules.
                formula1 = XlsbFutureFunctions.JoinLongText(list);
                role = FormulaRole.LongList;
                extended = false;
            }
            if (XlsbWorkbookMarkup.ReadBoolean(item, "allowBlank") == true) flags |= AllowBlankFlag;
            // showDropDown="1" hides the in-cell drop-down, which is what fSuppressCombo = 1 means.
            if (XlsbWorkbookMarkup.ReadBoolean(item, "showDropDown") == true) flags |= SuppressComboFlag;
            if (XlsbWorkbookMarkup.ReadBoolean(item, "showInputMessage") == true) flags |= ShowInputMessageFlag;
            if (XlsbWorkbookMarkup.ReadBoolean(item, "showErrorMessage") == true) flags |= ShowErrorMessageFlag;

            string references = item.Attribute("sqref") ?? string.Empty;
            using var ranges = new MemoryStream();
            XlsbPayloadWriter.WriteSqRfX(ranges, references, sheetName, "data-validation", MaximumRanges);
            ExcelSheet.TryGetRuleOrigin(references, out var origin);
            var anchor = (Row: origin.Row - 1, Column: origin.Column - 1);
            byte[]? first = hasFormula1 ? EncodeFormula(context, formula1!, role, anchor, ref extended) : null;
            byte[]? second = hasFormula2 ? EncodeFormula(context, formula2!, FormulaRole.Value, anchor, ref extended) : null;

            if (extended) {
                XlsbFutureRecord.WriteHeader(payload, references, sheetName, "data-validation", new[] { first, second }.OfType<byte[]>().ToArray());
                XlsbPayloadWriter.WriteUInt32(payload, flags | (first != null ? FirstFormulaFlag : 0U) | (second != null ? SecondFormulaFlag : 0U));
            } else {
                XlsbPayloadWriter.WriteUInt32(payload, flags);
                ranges.WriteTo(payload);
            }
            WriteString(payload, item.Attribute("errorTitle"), 32, "error title", sheetName);
            WriteString(payload, item.Attribute("error"), 225, "error message", sheetName);
            WriteString(payload, item.Attribute("promptTitle"), 32, "prompt title", sheetName);
            WriteString(payload, item.Attribute("prompt"), 255, "prompt", sheetName);

            if (!extended) {
                // An empty formula is two sizes of 0.
                foreach (byte[] formula in new[] { first ?? new byte[8], second ?? new byte[8] }) payload.Write(formula, 0, formula.Length);
            }
            return new XlsbGeneratedRecord(extended ? BrtDVal14 : BrtDVal, payload.ToArray());
        }

        private enum FormulaRole { Value, ListSource, ExplicitList, LongList }

        private static byte[] EncodeFormula(XlsbWorksheetFeatureContext context, string formula, FormulaRole role, (int Row, int Column) anchor, ref bool extended) {
            byte resultClass = role is FormulaRole.ListSource or FormulaRole.LongList ? ExcelNativeFormulaOperandTypes.Reference : ExcelNativeFormulaOperandTypes.Value;
            byte[] encoded = context.EncodeFormula(formula, "data-validation", resultClass);
            int cce = checked((int)BitConverter.ToUInt32(encoded, 0));
            if (cce < 1 || cce >= MaximumFormulaBytes) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the data-validation formula '{formula}' on worksheet '{context.Sheet.Name}' within the DVParsedFormula size limit.");
            }
            // Excel marks the call that joins a long list as a reference, like other list sources. PtgFuncVar is the last token.
            if (role == FormulaRole.LongList) encoded[4 + cce - 4] = 0x02 | ExcelNativeFormulaOperandTypes.Reference;
            string? reason = role == FormulaRole.LongList ? null : Validate(encoded, 4, cce, role, extended);
            if (reason != null && !extended && Validate(encoded, 4, cce, role, extended: true) == null) {
                extended = true;
                reason = null;
            }
            if (reason != null) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the data-validation formula '{formula}' on worksheet '{context.Sheet.Name}': {reason}");
            }
            // Excel keeps relative references in data validation formulas as offsets from the origin of the rule.
            var tokens = new byte[cce];
            Buffer.BlockCopy(encoded, 4, tokens, 0, cce);
            bool isVolatile = false;
            XlsbFormulaTokenScanner.Visit(tokens, 0, cce, (_, token, operand) => isVolatile |= token >= 0x20 && (token & 0x1F) == 0x02
                && BitConverter.ToUInt16(tokens, operand + 1) is OffsetFunction or IndirectFunction);
            XlsbRelativeReferenceTokens.ToOffsets(tokens, anchor.Row, anchor.Column);
            Buffer.BlockCopy(tokens, 0, encoded, 4, cce);
            if (!isVolatile) return encoded;
            // Like Excel, start with the PtgAttrSemi that marks a volatile formula.
            BitConverter.GetBytes(cce + 4).CopyTo(encoded, 0);
            return encoded.Take(4).Concat(new byte[] { 0x19, 0x01, 0, 0 }).Concat(encoded.Skip(4)).ToArray();
        }

        /// <summary>Applies the restrictions of DVParsedFormula (MS-XLSB 2.5.98.8) or FRTDVParsedFormula14 (2.5.58); returns why the tokens break them, or null.</summary>
        private static string? Validate(byte[] encoded, int start, int length, FormulaRole role, bool extended) {
            var tokens = new List<(int Offset, byte Token, int Operand)>();
            try {
                XlsbFormulaTokenScanner.Visit(encoded, start, length, (offset, token, operand) => tokens.Add((offset, token, operand)));
            } catch (NotSupportedException) {
                return "the formula uses tokens a data validation cannot hold";
            }
            if (role == FormulaRole.ExplicitList) {
                // Excel stores an explicit list as one PtgStr holding the items exactly as typed, separators included.
                return tokens.Count == 1 && tokens[0].Token == 0x17 ? null : "an explicit list must be a single string constant";
            }
            bool otherSheet = false;
            foreach (var entry in tokens) {
                byte token = entry.Token;
                int kind = token & 0x1F;
                bool classed = token >= 0x20;
                if (token is 0x01 or 0x18 or 0x0F or 0x10
                    || classed && (kind is 0x00 or 0x06 or 0x08 || !extended && kind is 0x19 or 0x1A or 0x1C)) {
                    return "data validation formulas cannot use array constants, intersections, unions or structured references";
                }
                if (classed && kind is 0x1A or 0x1B or 0x1C or 0x1D) otherSheet = true;
            }
            if (role == FormulaRole.ListSource) {
                // MS-XLSB allows only a range alone here, but Excel itself writes calls such as OFFSET(Lists!$A$1,0,0,3) and reads them.
                if (otherSheet && tokens.Count != 1 && !extended) return "only an Excel 2010 rule may use another sheet in a calculated list source";
                return IsValueType(encoded, tokens) ? "a list source must be a range, a name or a function that returns a reference" : null;
            }
            if (otherSheet && !extended) return "only an Excel 2010 rule may refer to another sheet outside a list source";
            if (tokens.Count == 1 && tokens[0].Token >= 0x20 && (tokens[0].Token & 0x1F) is 0x05 or 0x0B or 0x0D or 0x1B or 0x1D) {
                return "a range alone is not a value";
            }
            return IsValueType(encoded, tokens) ? null : "the formula must produce a value";
        }

        /// <summary>Whether the root of the parse tree is a VALUE_TYPE (MS-XLSB 2.5.98.88).</summary>
        private static bool IsValueType(byte[] encoded, List<(int Offset, byte Token, int Operand)> tokens) {
            for (int index = tokens.Count - 1; index >= 0; index--) {
                byte token = tokens[index].Token;
                // Display tokens: PtgParen and PtgAttrSpace/PtgAttrSpaceSemi.
                if (token == 0x15 || token == 0x19 && encoded[tokens[index].Operand] is 0x40 or 0x41) continue;
                // PtgIsect, PtgUnion and PtgRange combine references; other untyped tokens produce values.
                if (token is 0x0F or 0x10 or 0x11) return false;
                if (token < 0x20) return true;
                int kind = token & 0x1F;
                if (kind is 0x0A or 0x0B or 0x1C or 0x1D) return true;
                return (token & 0x60) != ExcelNativeFormulaOperandTypes.Reference;
            }
            return true;
        }

        private static bool IsStringLiteral(string formula) {
            string text = formula.StartsWith("=", StringComparison.Ordinal) ? formula.Substring(1) : formula;
            return text.TrimStart().StartsWith("\"", StringComparison.Ordinal);
        }

        private static void WriteString(MemoryStream payload, string? value, int maximumLength, string purpose, string sheetName) {
            // The binary string holds a line break itself where the XML attribute holds _x000a_.
            if (value != null) value = Utilities.ExcelSanitizer.DecodeXString(value);
            if (value != null && value.Length > maximumLength) {
                throw new NotSupportedException($"Native XLSB generation supports data-validation {purpose}s of at most {maximumLength} characters on worksheet '{sheetName}'.");
            }
            XlsbPayloadWriter.WriteNullableWideString(payload, value);
        }

        private static int IndexOf(string[] values, string? value, int defaultIndex, string purpose, string sheetName) {
            if (value == null) return defaultIndex;
            int index = Array.IndexOf(values, value);
            if (index < 0) throw new NotSupportedException($"Native XLSB generation cannot encode the data-validation {purpose} '{value}' on worksheet '{sheetName}'.");
            return index;
        }
    }
}

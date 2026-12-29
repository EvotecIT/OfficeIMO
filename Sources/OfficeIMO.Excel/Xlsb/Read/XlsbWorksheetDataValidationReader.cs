using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;
using W = OfficeIMO.Excel.Xlsb.Write.XlsbWorksheetDataValidationWriter;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>
    /// Decodes a DVALS collection (MS-XLSB 2.4.55, 2.4.356) into dataValidations. The optional alternate-content blocks
    /// inside it are consumed too: ACDVALLIST (BrtDValList) replaces formula1 of the next BrtDVal, and ACUID revision
    /// identifiers are not part of the model. The rules of a DVALS14 collection (2.4.56, 2.4.357) become the Excel 2010
    /// validation extension of the worksheet.
    /// </summary>
    internal sealed class XlsbWorksheetDataValidationReader {
        private readonly XlsbWorksheetFeatureReader _owner;
        private OfficeXmlNode _current;
        private bool _seen;
        private bool _extended;
        private int _alternateContentDepth;
        // In the order of DValStrings (MS-XLSB 2.5.37).
        private static readonly string[] TextAttributes = { "errorTitle", "error", "promptTitle", "prompt" };
        private string? _pendingList;
        // Lists of more than 255 characters. The native record is an ordinary one, but SpreadsheetML only allows them in an Excel 2010 rule.
        private readonly List<OfficeXmlNode> _longLists = new();
        private OfficeXmlNode _ordinary;

        internal XlsbWorksheetDataValidationReader(XlsbWorksheetFeatureReader owner) => _owner = owner;

        internal bool TryRead(XlsbRecord record) {
            switch (record.Type) {
                case W.BrtBeginDVals:
                    if (_current.Exists || _seen) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains a repeated data-validation collection.");
                    }
                    if (record.Data.Length < 18) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains a truncated BrtBeginDVals record.");
                    }
                    _seen = true;
                    _current = _owner.CreateFeature("dataValidations");
                    ReadSettings(record.Data, 0);
                    return true;
                case W.BrtBeginDVals14 when _current.IsNone:
                    _extended = true;
                    _current = _owner.CreateExtension(W.ElementName);
                    if (record.Data.Length >= 22) ReadSettings(record.Data, 4);
                    else ReportUndecoded(record);
                    return true;
                // A BrtDVal outside DVALS breaks the WORKSHEET grammar; it stays a preserved record as before.
                case W.BrtDVal when _current.Exists && !_extended:
                case W.BrtDVal14 when _extended:
                    OfficeXmlNode validation = _extended ? ReadExtendedValidation(record.Data, _pendingList) : ReadValidation(record.Data, _pendingList);
                    _pendingList = null;
                    if (validation.IsNone) ReportUndecoded(record);
                    else if (!_extended && !validation.Is(OfficeXmlNamespaces.SpreadsheetML, "dataValidation")) _longLists.Add(validation);
                    else _current.Append(validation);
                    return true;
                case W.BrtACBegin when _current.Exists:
                    _alternateContentDepth++;
                    return true;
                case W.BrtACEnd when _current.Exists:
                    if (_alternateContentDepth == 0) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains an unmatched BrtACEnd record.");
                    }
                    _alternateContentDepth--;
                    return true;
                case W.BrtUid when _current.Exists && _alternateContentDepth > 0:
                    return true;
                case W.BrtDValList when _current.Exists && _alternateContentDepth > 0:
                    int offset = 0;
                    _pendingList = ReadWideString(record.Data, ref offset);
                    return true;
                case W.BrtEndDVals14 when _extended:
                case W.BrtEndDVals when !_extended:
                    if (_current.IsNone || _alternateContentDepth != 0) {
                        throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains an unmatched data-validation end record.");
                    }
                    if (_extended) AppendLongLists(_current);
                    else _ordinary = _current;
                    // OfficeIMO states the derived count on save; project it the same way so unchanged content compares equal.
                    int count = _current.Children().Count;
                    if (count != 0) _current.SetUInt32Attribute("count", (uint)count);
                    if (count != 0 && _extended) _owner.AddExtension(ExcelSheet.Validation2010Extension, _current);
                    else if (count != 0) _owner.Sheet.AddFeatureElement(_current);
                    _current = default;
                    _extended = false;
                    return true;
                default:
                    return false;
            }
        }

        internal void Complete() {
            if (_current.Exists) {
                throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains an unterminated data-validation collection.");
            }
            if (_longLists.Count == 0) return;
            OfficeXmlNode collection = _owner.CreateExtension(W.ElementName);
            AppendLongLists(collection);
            foreach (string setting in new[] { "disablePrompts", "xWindow", "yWindow" }) collection.SetAttribute(setting, _ordinary.Attribute(setting));
            collection.SetUInt32Attribute("count", (uint)collection.Children().Count);
            _owner.AddExtension(ExcelSheet.Validation2010Extension, collection);
        }

        private void AppendLongLists(OfficeXmlNode collection) {
            foreach (OfficeXmlNode rule in _longLists) collection.Append(rule);
            _longLists.Clear();
        }

        // The rules that can be read are shown; the flag keeps a save from replacing the native records of the others.
        private void ReportUndecoded(XlsbRecord record) {
            if (!_owner.Sheet.HasUndecodedDataValidations) {
                _owner.Workbook.AddDiagnostic(new XlsbImportDiagnostic(
                    "xlsb-data-validation-undecoded",
                    OfficeDiagnosticSeverity.Warning,
                    $"Worksheet '{_owner.Sheet.Name}' has data validations that OfficeIMO cannot decode; they are kept only while they stay unchanged in a native XLSB save.",
                    _owner.PartName, record.Type, record.Offset));
            }
            _owner.Sheet.HasUndecodedDataValidations = true;
        }

        private void ReadSettings(byte[] data, int offset) {
            if ((data[offset] & 0x01) != 0) _current.SetBooleanAttribute("disablePrompts", true);
            uint xLeft = BitConverter.ToUInt32(data, offset + 2);
            uint yTop = BitConverter.ToUInt32(data, offset + 6);
            if (xLeft != 0) _current.SetUInt32Attribute("xWindow", xLeft);
            if (yTop != 0) _current.SetUInt32Attribute("yWindow", yTop);
        }

        /// <summary>Decodes one BrtDVal; none when a value or formula has no SpreadsheetML form OfficeIMO can produce.</summary>
        private OfficeXmlNode ReadValidation(byte[] data, string? listFormula) {
            if (data.Length < 4) throw new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains a truncated BrtDVal record.");
            uint flags = BitConverter.ToUInt32(data, 0);
            int offset = 4;
            string references = XlsbWorksheetFeatureReader.ReadSqRfX(data, ref offset, _owner.PartName);
            string?[] texts = ReadTexts(data, ref offset);
            if (references.Length == 0) return default;
            int anchorOffset = 8;
            XlsbCellRange first = XlsbWorksheetFeatureReader.ReadRfX(data, ref anchorOffset, _owner.PartName);
            var anchor = (Row: first.FirstRow - 1, Column: first.FirstColumn - 1);
            string? formula1 = _owner.ReadFormula(data, ref offset, anchor);
            string? formula2 = _owner.ReadFormula(data, ref offset, anchor);
            return Project(flags, references, texts, formula1, formula2, listFormula);
        }

        /// <summary>Decodes one BrtDVal14; none when it can't be shown, a damaged record included.</summary>
        private OfficeXmlNode ReadExtendedValidation(byte[] data, string? listFormula) {
            try {
                int offset = 0;
                var (references, formulas) = XlsbFutureRecord.ReadHeader(data, ref offset, _owner.PartName);
                if (string.IsNullOrEmpty(references) || offset > data.Length - 4) return default;
                uint flags = BitConverter.ToUInt32(data, offset);
                offset += 4;
                string?[] texts = ReadTexts(data, ref offset);
                bool first = (flags & W.FirstFormulaFlag) != 0, second = (flags & W.SecondFormulaFlag) != 0;
                if (formulas.Count != (first ? 1 : 0) + (second ? 1 : 0)
                    || !XlsbPayloadWriter.TryParseRange(references!.Split(' ')[0], out int row, out int column, out _, out _)) return default;
                string? Read(bool exists, int index) {
                    int start = 0;
                    return exists ? _owner.ReadFormula(formulas[index], ref start, (row - 1, column - 1)) : string.Empty;
                }
                return Project(flags, references, texts, Read(first, 0), Read(second, first ? 1 : 0), listFormula);
            } catch (InvalidDataException) {
                return default;
            }
        }

        private string?[] ReadTexts(byte[] data, ref int offset) {
            var texts = new string?[4];
            for (int index = 0; index < texts.Length; index++) texts[index] = ReadNullableWideString(data, ref offset);
            return texts;
        }

        /// <summary>Creates the rule in the form of its collection. An empty formula is one the record doesn't have.</summary>
        private OfficeXmlNode Project(uint flags, string references, string?[] texts, string? formula1, string? formula2, string? listFormula) {
            int valType = (int)(flags & 0x0F);
            int errStyle = (int)((flags >> 4) & 0x07);
            int imeMode = (int)((flags >> 10) & 0xFF);
            int typOperator = (int)((flags >> 20) & 0x0F);
            // Excel also writes this text as one quoted item after another, which is no formula; the rule has the list itself.
            if (listFormula != null && valType == 3 && XlsbFutureFunctions.TryReadTextConstant(listFormula, out _)) formula1 = listFormula;

            if (valType >= W.Types.Length || errStyle >= W.ErrorStyles.Length || imeMode >= W.ImeModes.Length
                || !W.IgnoresOperator(valType) && typOperator >= W.Operators.Length
                || formula1 == null || formula2 == null) {
                return default;
            }

            if (valType == 3) formula1 = XlsbFutureFunctions.ExpandLongText(formula1);
            bool extended = _extended || valType == 3 && XlsbFutureFunctions.IsLongTextConstant(formula1);
            OfficeXmlNode validation = extended ? _owner.CreateExtension("dataValidation") : XlsbWorksheetMarkup.Create(_current, "dataValidation");
            if (valType != 0) validation.SetAttribute("type", W.Types[valType]);
            if (errStyle != 0) validation.SetAttribute("errorStyle", W.ErrorStyles[errStyle]);
            if (imeMode != 0) validation.SetAttribute("imeMode", W.ImeModes[imeMode]);
            if (!W.IgnoresOperator(valType)) validation.SetAttribute("operator", W.Operators[typOperator]);
            if ((flags & W.AllowBlankFlag) != 0) validation.SetBooleanAttribute("allowBlank", true);
            if ((flags & W.SuppressComboFlag) != 0) validation.SetBooleanAttribute("showDropDown", true);
            if ((flags & W.ShowInputMessageFlag) != 0) validation.SetBooleanAttribute("showInputMessage", true);
            if ((flags & W.ShowErrorMessageFlag) != 0) validation.SetBooleanAttribute("showErrorMessage", true);
            for (int index = 0; index < TextAttributes.Length; index++) {
                if (texts[index] is { } text) validation.SetAttribute(TextAttributes[index], Utilities.ExcelSanitizer.EncodeAttributeXString(text));
            }
            if (!extended) validation.SetAttribute("sqref", references);
            // formula1 is ignored for "any value" and formula2 is ignored unless the operator takes two bounds.
            if (valType != 0 && formula1.Length != 0) AppendFormula(validation, "formula1", formula1, extended);
            if (!W.IgnoresOperator(valType) && typOperator <= 1 && formula2.Length != 0) AppendFormula(validation, "formula2", formula2, extended);
            if (extended) XlsbFutureRecord.AppendText(validation, "sqref", references);
            return validation;
        }

        private static void AppendFormula(OfficeXmlNode validation, string name, string formula, bool extended) {
            if (extended) XlsbFutureRecord.AppendText(XlsbFutureRecord.Append2010(validation, name), "f", formula);
            else XlsbWorksheetMarkup.Append(validation, name).SetInnerText(formula);
        }

        private string? ReadNullableWideString(byte[] data, ref int offset) {
            if (offset > data.Length - 4) throw new InvalidDataException($"A string in '{_owner.PartName}' is truncated.");
            if (BitConverter.ToUInt32(data, offset) == 0xFFFFFFFFU) {
                offset += 4;
                return null;
            }
            return ReadWideString(data, ref offset);
        }

        private string ReadWideString(byte[] data, ref int offset) {
            if (offset > data.Length - 4) throw new InvalidDataException($"A string in '{_owner.PartName}' is truncated.");
            uint length = BitConverter.ToUInt32(data, offset);
            offset += 4;
            if (length > (uint)(data.Length - offset) / 2) throw new InvalidDataException($"A string in '{_owner.PartName}' is truncated.");
            string value = System.Text.Encoding.Unicode.GetString(data, offset, (int)length * 2);
            offset += (int)length * 2;
            return value;
        }
    }
}

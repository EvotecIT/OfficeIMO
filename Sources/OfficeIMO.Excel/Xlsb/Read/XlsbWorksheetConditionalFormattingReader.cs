using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Styles;
using W = OfficeIMO.Excel.Xlsb.Write.XlsbWorksheetConditionalFormattingWriter;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>
    /// Decodes CONDITIONALFORMATTING collections (MS-XLSB 2.4.34, 2.4.23) into conditionalFormatting elements. A collection
    /// whose content has no SpreadsheetML equivalent here is left unprojected and
    /// recorded in <see cref="Model.XlsbSheet.HasUnprojectedConditionalFormatting"/> so a rewrite keeps or refuses it.
    /// </summary>
    internal sealed class XlsbWorksheetConditionalFormattingReader {
        private const int BrtFrtBegin = 35;
        private const int BrtFrtEnd = 36;

        private readonly XlsbWorksheetFeatureReader _owner;
        private OfficeXmlNode _collection;
        private int _declaredRules;
        private OfficeXmlNode _rule;
        private Guid? _link;
        private OfficeXmlNode _visual;
        private int _visualEnd;
        private readonly List<OfficeXmlNode> _values = new List<OfficeXmlNode>();
        private readonly List<OfficeXmlNode> _colors = new List<OfficeXmlNode>();
        private bool _unprojected;
        private int _futureDepth;
        private XlsbRecord? _unprojectedRecord;

        internal XlsbWorksheetConditionalFormattingReader(XlsbWorksheetFeatureReader owner) => _owner = owner;

        internal bool TryRead(XlsbRecord record) {
            if (_collection.IsNone) {
                if (record.Type != W.BrtBeginConditionalFormatting) return false;
                BeginCollection(record);
                return true;
            }
            if (_futureDepth > 0) {
                if (record.Type == BrtFrtBegin) _futureDepth++;
                else if (record.Type == BrtFrtEnd) _futureDepth--;
                else if (record.Type == Write.XlsbExtendedConditionalFormattingWriter.BrtCFRuleExt && _rule.Exists && _link == null && record.Data.Length == 20) {
                    var id = new byte[16];
                    Buffer.BlockCopy(record.Data, 4, id, 0, 16);
                    _link = new Guid(id);
                } else MarkUnprojected(record);
                return true;
            }
            switch (record.Type) {
                case W.BrtBeginCFRule:
                    if (_rule.Exists) throw Invalid("a nested BrtBeginCFRule record");
                    _rule = ReadRule(record);
                    return true;
                case W.BrtEndCFRule:
                    if (_rule.IsNone || _visual.Exists) throw Invalid("an unmatched BrtEndCFRule record");
                    if (IsVisual(_rule) && _rule.FirstChild.IsNone) MarkUnprojected(record);
                    if (_link is Guid link) {
                        OfficeXmlNode extension = XlsbWorksheetMarkup.Append(XlsbWorksheetMarkup.Append(_rule, "extLst"), "ext");
                        extension.SetAttribute("uri", ExcelExtensionUris.ConditionalFormattingLink);
                        XlsbFutureRecord.Append2010(extension, "id").SetInnerText(link.ToString("B").ToUpperInvariant());
                        _link = null;
                    }
                    _collection.Append(_rule);
                    _rule = default;
                    return true;
                case W.BrtBeginColorScale:
                case W.BrtBeginDatabar:
                case W.BrtBeginIconSet:
                    if (_rule.IsNone || _visual.Exists || _rule.FirstChild.Exists) throw Invalid("a misplaced color scale, data bar or icon set");
                    BeginVisual(record);
                    return true;
                case W.BrtCFVO:
                    if (_visual.IsNone) throw Invalid("a BrtCFVO record outside a color scale, data bar or icon set");
                    _values.Add(ReadValueObject(record));
                    return true;
                case W.BrtColor:
                    if (_visual.IsNone) throw Invalid("a BrtColor record outside a color scale or data bar");
                    OfficeXmlNode color = XlsbWorksheetMarkup.Create(_visual, "color");
                    XlsbStylesheetMarkup.WriteColor(color, XlsbStylesheetReader.ReadColor(new XlsbBinaryCursor(record.Data)));
                    _colors.Add(color);
                    return true;
                case W.BrtEndColorScale:
                case W.BrtEndDatabar:
                case W.BrtEndIconSet:
                    if (_visual.IsNone || record.Type != _visualEnd) throw Invalid("an unmatched color scale, data bar or icon set end record");
                    EndVisual(record);
                    return true;
                case W.BrtEndConditionalFormatting:
                    if (_rule.Exists) throw Invalid("a conditional formatting collection that ends inside a rule");
                    EndCollection(record);
                    return true;
                case BrtFrtBegin:
                    _futureDepth = 1;
                    return true;
                default:
                    MarkUnprojected(record);
                    return true;
            }
        }

        internal void Complete() {
            if (_collection.Exists) throw Invalid("an unterminated conditional formatting collection");
        }

        private void BeginCollection(XlsbRecord record) {
            if (record.Data.Length < 12) throw Invalid("a truncated BrtBeginConditionalFormatting record");
            _declaredRules = BitConverter.ToInt32(record.Data, 0);
            bool pivot = BitConverter.ToUInt32(record.Data, 4) != 0;
            int offset = 8;
            _collection = _owner.CreateFeature("conditionalFormatting");
            _collection.SetAttribute("sqref", XlsbWorksheetFeatureReader.ReadSqRfX(record.Data, ref offset, _owner.PartName));
            if (pivot) _collection.SetBooleanAttribute("pivot", true);
            _unprojected = false;
            _unprojectedRecord = null;
        }

        private void EndCollection(XlsbRecord record) {
            OfficeXmlNode collection = _collection;
            _collection = default;
            if (!_unprojected && collection.Children(OfficeXmlNamespaces.SpreadsheetML, "cfRule").Count != _declaredRules) MarkUnprojected(record);
            if (_unprojected) {
                _owner.Sheet.HasUnprojectedConditionalFormatting = true;
                XlsbRecord source = _unprojectedRecord ?? record;
                _owner.Workbook.AddDiagnostic(new XlsbImportDiagnostic(
                    "xlsb-conditional-formatting-preserved",
                    OfficeDiagnosticSeverity.Warning,
                    "Preserved an XLSB conditional formatting collection that is not projected into the editable worksheet model.",
                    _owner.PartName,
                    source.Type,
                    source.Offset));
                return;
            }
            _owner.Sheet.AddFeatureElement(collection);
        }

        private OfficeXmlNode ReadRule(XlsbRecord record) {
            var cursor = new XlsbBinaryCursor(record.Data);
            try {
                uint type = cursor.ReadUInt32();
                uint template = cursor.ReadUInt32();
                uint differentialFormat = cursor.ReadUInt32();
                int priority = cursor.ReadInt32();
                uint parameter = cursor.ReadUInt32();
                cursor.Skip(8);
                ushort flags = cursor.ReadUInt16();
                uint[] formulaSizes = { cursor.ReadUInt32(), cursor.ReadUInt32(), cursor.ReadUInt32() };
                uint textLength = cursor.ReadUInt32();
                string? text = null;
                if (textLength != 0xFFFFFFFFU) {
                    if (textLength > 255U) throw Invalid("a BrtBeginCFRule text longer than 255 characters");
                    text = System.Text.Encoding.Unicode.GetString(cursor.ReadBytes((int)textLength * 2));
                }
                int offset = cursor.Position;
                var formulas = new List<string?>();
                (int Row, int Column) anchor = Anchor();
                foreach (uint size in formulaSizes) {
                    if (size != 0) formulas.Add(_owner.ReadFormula(record.Data, ref offset, anchor));
                }
                if (offset != record.Data.Length) throw Invalid("a BrtBeginCFRule record with trailing data");

                OfficeXmlNode rule = XlsbWorksheetMarkup.Create(_collection, "cfRule");
                bool projected = Project(rule, type, template, parameter, flags, text, formulaSizes);
                if (differentialFormat != 0xFFFFFFFFU && !IsVisual(rule)) rule.SetUInt32Attribute("dxfId", differentialFormat);
                rule.SetInt32Attribute("priority", priority);
                if ((flags & 0x0002) != 0) rule.SetBooleanAttribute("stopIfTrue", true);
                // rgce3 of a visual rule has no SpreadsheetML equivalent.
                if (!projected || formulas.Any(formula => formula == null) || formulaSizes[2] != 0) {
                    MarkUnprojected(record);
                } else {
                    foreach (string? formula in formulas) XlsbWorksheetMarkup.Append(rule, "formula").SetInnerText(formula!);
                }
                return rule;
            } catch (EndOfStreamException exception) {
                throw new InvalidDataException($"The BrtBeginCFRule record at offset {record.Offset} in '{_owner.PartName}' is truncated.", exception);
            }
        }

        // Applies the type-specific attributes; false when the type/template pair or its formulas have no projection.
        internal static bool Project(OfficeXmlNode rule, uint type, uint template, uint parameter, ushort flags, string? text, uint[] sizes) {
            int formulas = sizes.Take(2).Count(size => size != 0);
            switch (type) {
                case W.TypeCellIs when template == W.TemplateExpression && parameter >= 1 && parameter <= 8:
                    rule.SetAttribute("type", "cellIs");
                    rule.SetAttribute("operator", W.CellOperators[parameter - 1]);
                    return formulas == (parameter <= 2 ? 2 : 1);
                case W.TypeExpression:
                    return ProjectExpression(rule, template, parameter, flags, text, formulas);
                case W.TypeFilter when template == W.TemplateFilter:
                    rule.SetAttribute("type", "top10");
                    if ((flags & 0x0010) != 0) rule.SetBooleanAttribute("percent", true);
                    if ((flags & 0x0008) != 0) rule.SetBooleanAttribute("bottom", true);
                    rule.SetUInt32Attribute("rank", parameter);
                    return formulas == 0;
                case W.TypeGradient when template == W.TemplateGradient:
                    rule.SetAttribute("type", "colorScale");
                    return formulas == 0;
                case W.TypeDataBar when template == W.TemplateDataBar:
                    rule.SetAttribute("type", "dataBar");
                    return formulas == 0;
                case W.TypeMultiState when template == W.TemplateMultiState:
                    rule.SetAttribute("type", "iconSet");
                    return formulas == 0;
                default:
                    return false;
            }
        }

        private static bool ProjectExpression(OfficeXmlNode rule, uint template, uint parameter, ushort flags, string? text, int formulas) {
            switch (template) {
                case W.TemplateFormula:
                    rule.SetAttribute("type", "expression");
                    return formulas == 1;
                case W.TemplateContainsText when parameter < 4 && !string.IsNullOrEmpty(text):
                    rule.SetAttribute("type", W.TextOperators[parameter].Type);
                    rule.SetAttribute("operator", W.TextOperators[parameter].Operator);
                    rule.SetAttribute("text", text);
                    return formulas == 1;
                case W.TemplateContainsBlanks:
                    rule.SetAttribute("type", "containsBlanks");
                    return formulas == 1;
                case W.TemplateContainsNoBlanks:
                    rule.SetAttribute("type", "notContainsBlanks");
                    return formulas == 1;
                case W.TemplateContainsErrors:
                    rule.SetAttribute("type", "containsErrors");
                    return formulas == 1;
                case W.TemplateContainsNoErrors:
                    rule.SetAttribute("type", "notContainsErrors");
                    return formulas == 1;
                case W.TemplateUniqueValues:
                    rule.SetAttribute("type", "uniqueValues");
                    return formulas == 0;
                case W.TemplateDuplicateValues:
                    rule.SetAttribute("type", "duplicateValues");
                    return formulas == 0;
                case W.TemplateAboveAverage:
                case W.TemplateBelowAverage:
                case W.TemplateEqualAboveAverage:
                case W.TemplateEqualBelowAverage:
                    rule.SetAttribute("type", "aboveAverage");
                    if (template is W.TemplateBelowAverage or W.TemplateEqualBelowAverage) rule.SetBooleanAttribute("aboveAverage", false);
                    if (template is W.TemplateEqualAboveAverage or W.TemplateEqualBelowAverage) rule.SetBooleanAttribute("equalAverage", true);
                    if (parameter > 3) return false;
                    if (parameter != 0) rule.SetInt32Attribute("stdDev", (int)parameter);
                    return formulas == 0;
                default:
                    int period = Array.FindIndex(W.TimePeriods, item => item.Template == template);
                    if (period < 0 || W.TimePeriods[period].Parameter != parameter) return false;
                    rule.SetAttribute("type", "timePeriod");
                    rule.SetAttribute("timePeriod", W.TimePeriods[period].Period);
                    return formulas == 1;
            }
        }

        // The top-left cell of the first range; CFParsedFormula PtgRefN offsets are relative to it.
        private (int Row, int Column) Anchor() {
            string first = _collection.Attribute("sqref")!.Split(' ')[0];
            Write.XlsbPayloadWriter.TryParseRange(first, out int row, out int column, out _, out _);
            return (row - 1, column - 1);
        }

        private static bool IsVisual(OfficeXmlNode rule) {
            return rule.Attribute("type") is "colorScale" or "dataBar" or "iconSet";
        }

        private void BeginVisual(XlsbRecord record) {
            _values.Clear();
            _colors.Clear();
            switch (record.Type) {
                case W.BrtBeginColorScale:
                    _visual = XlsbWorksheetMarkup.Create(_rule, "colorScale");
                    _visualEnd = W.BrtEndColorScale;
                    break;
                case W.BrtBeginDatabar: {
                    if (record.Data.Length < 3) throw Invalid("a truncated BrtBeginDatabar record");
                    OfficeXmlNode dataBar = XlsbWorksheetMarkup.Create(_rule, "dataBar");
                    if (record.Data[0] != 10) dataBar.SetUInt32Attribute("minLength", record.Data[0]);
                    if (record.Data[1] != 90) dataBar.SetUInt32Attribute("maxLength", record.Data[1]);
                    if (record.Data[2] == 0) dataBar.SetBooleanAttribute("showValue", false);
                    _visual = dataBar;
                    _visualEnd = W.BrtEndDatabar;
                    break;
                }
                default: {
                    if (record.Data.Length < 6) throw Invalid("a truncated BrtBeginIconSet record");
                    uint set = BitConverter.ToUInt32(record.Data, 0);
                    ushort flags = BitConverter.ToUInt16(record.Data, 4);
                    OfficeXmlNode iconSet = XlsbWorksheetMarkup.Create(_rule, "iconSet");
                    if (set <= 16U) iconSet.SetAttribute("iconSet", W.IconSets[set]);
                    else MarkUnprojected(record);
                    if ((flags & 0x0002) != 0) iconSet.SetBooleanAttribute("showValue", false);
                    if ((flags & 0x0004) != 0) iconSet.SetBooleanAttribute("reverse", true);
                    _visual = iconSet;
                    _visualEnd = W.BrtEndIconSet;
                    break;
                }
            }
        }

        private void EndVisual(XlsbRecord record) {
            OfficeXmlNode visual = _visual;
            _visual = default;
            bool valid = visual.LocalName switch {
                "colorScale" => _values.Count is 2 or 3 && _colors.Count == _values.Count,
                "dataBar" => _values.Count == 2 && _colors.Count == 1,
                _ => _values.Count is >= 3 and <= 5 && _colors.Count == 0,
            };
            if (!valid || _rule.Attribute("type") != visual.LocalName) {
                MarkUnprojected(record);
                return;
            }
            foreach (OfficeXmlNode value in _values) visual.Append(value);
            foreach (OfficeXmlNode color in _colors) visual.Append(color);
            _rule.Append(visual);
        }

        private OfficeXmlNode ReadValueObject(XlsbRecord record) {
            var cursor = new XlsbBinaryCursor(record.Data);
            try {
                uint type = cursor.ReadUInt32();
                double number = cursor.ReadDouble();
                cursor.ReadUInt32(); // fSaveGTE
                bool greaterOrEqual = cursor.ReadUInt32() != 0;
                uint formulaSize = cursor.ReadUInt32();
                string? formula = null;
                // MS-XLSB 2.4.334: cbFmla and the formula are ignored for CFVOMIN and CFVOMAX thresholds.
                if (formulaSize != 0 && type is not (2 or 3)) {
                    int offset = cursor.Position;
                    formula = _owner.ReadFormula(record.Data, ref offset);
                    if (formula == null) MarkUnprojected(record);
                }
                int index = Array.FindIndex(W.ValueObjectTypes, item => item.Value == type && type <= 7);
                OfficeXmlNode value = XlsbWorksheetMarkup.Create(_visual, "cfvo");
                if (index < 0) {
                    MarkUnprojected(record);
                    return value;
                }
                value.SetAttribute("type", W.ValueObjectTypes[index].Type);
                if (formula != null) value.SetAttribute("val", formula);
                else if (type is 1 or 4 or 5) value.SetAttribute("val", InvariantNumberText.GetExact(number));
                if (_visual.LocalName == "iconSet" && !greaterOrEqual) value.SetBooleanAttribute("gte", false);
                return value;
            } catch (EndOfStreamException exception) {
                throw new InvalidDataException($"The BrtCFVO record at offset {record.Offset} in '{_owner.PartName}' is truncated.", exception);
            }
        }

        private void MarkUnprojected(XlsbRecord record) {
            if (_unprojected) return;
            _unprojected = true;
            _unprojectedRecord = record;
        }

        private InvalidDataException Invalid(string description) =>
            new InvalidDataException($"The XLSB worksheet part '{_owner.PartName}' contains {description}.");
    }
}

using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Encodes worksheet conditionalFormatting elements as CONDITIONALFORMATTING collections (MS-XLSB 2.4.34, 2.4.23,
    /// 2.4.28, 2.4.43, 2.4.91, 2.4.334, 2.4.337). Office 2010 extension rules (x14) are refused.
    /// </summary>
    internal static class XlsbWorksheetConditionalFormattingWriter {
        internal const int BrtBeginConditionalFormatting = 461;
        internal const int BrtEndConditionalFormatting = 462;
        internal const int BrtBeginCFRule = 463;
        internal const int BrtEndCFRule = 464;
        internal const int BrtBeginIconSet = 465;
        internal const int BrtEndIconSet = 466;
        internal const int BrtBeginDatabar = 467;
        internal const int BrtEndDatabar = 468;
        internal const int BrtBeginColorScale = 469;
        internal const int BrtEndColorScale = 470;
        internal const int BrtCFVO = 471;
        internal const int BrtColor = 564;
        private const int MaximumRanges = 8192;
        private const uint NoDifferentialFormat = 0xFFFFFFFFU;

        // CFType (MS-XLSB 2.5.18).
        internal const uint TypeCellIs = 1, TypeExpression = 2, TypeGradient = 3, TypeDataBar = 4, TypeFilter = 5, TypeMultiState = 6;

        // CFTemp (MS-XLSB 2.5.16).
        internal const uint TemplateExpression = 0x00, TemplateFormula = 0x01, TemplateGradient = 0x02, TemplateDataBar = 0x03,
            TemplateMultiState = 0x04, TemplateFilter = 0x05, TemplateUniqueValues = 0x07, TemplateContainsText = 0x08,
            TemplateContainsBlanks = 0x09, TemplateContainsNoBlanks = 0x0A, TemplateContainsErrors = 0x0B, TemplateContainsNoErrors = 0x0C,
            TemplateAboveAverage = 0x19, TemplateBelowAverage = 0x1A, TemplateDuplicateValues = 0x1B,
            TemplateEqualAboveAverage = 0x1D, TemplateEqualBelowAverage = 0x1E;

        /// <summary>CFOper (MS-XLSB 2.5.15) values 1 through 8, in order.</summary>
        internal static readonly string[] CellOperators = {
            "between",
            "notBetween",
            "equal",
            "notEqual",
            "greaterThan",
            "lessThan",
            "greaterThanOrEqual",
            "lessThanOrEqual",
        };

        /// <summary>CFTextOper (MS-XLSB 2.5.17) values 0 through 3 with their SpreadsheetML rule type and operator.</summary>
        internal static readonly (string Type, string Operator)[] TextOperators = {
            ("containsText", "containsText"),
            ("notContainsText", "notContains"),
            ("beginsWith", "beginsWith"),
            ("endsWith", "endsWith"),
        };

        /// <summary>Time periods with their CFTemp template (0x0F through 0x18) and CFDateOper (MS-XLSB 2.5.12) parameter.</summary>
        internal static readonly (string Period, uint Template, uint Parameter)[] TimePeriods = {
            ("today", 0x0F, 0),
            ("tomorrow", 0x10, 6),
            ("yesterday", 0x11, 1),
            ("last7Days", 0x12, 2),
            ("lastMonth", 0x13, 5),
            ("nextMonth", 0x14, 8),
            ("thisWeek", 0x15, 3),
            ("nextWeek", 0x16, 7),
            ("lastWeek", 0x17, 4),
            ("thisMonth", 0x18, 9),
        };

        /// <summary>CFVOtype (MS-XLSB 2.5.19) values with their SpreadsheetML cfvo type.</summary>
        internal static readonly (string Type, uint Value)[] ValueObjectTypes = {
            ("num", 1),
            ("min", 2),
            ("max", 3),
            ("percent", 4),
            ("percentile", 5),
            ("formula", 7),
        };

        /// <summary>KPISets (MS-XLSB 2.5.86) in value order, starting at 0.</summary>
        internal static readonly string[] IconSets = {
            "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1",
            "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
            "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating",
            "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating",
            "5Quarters",
        };

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) =>
            records.ConditionalFormatting.AddRange(Create(context));

        internal static IReadOnlyList<XlsbGeneratedRecord> Create(XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] collections = context.WorksheetMarkup.Children(OfficeXmlNamespaces.SpreadsheetML, "conditionalFormatting").ToList().ToArray();
            if (collections.Length == 0) return Array.Empty<XlsbGeneratedRecord>();
            string sheetName = context.Sheet.Name;
            OfficeXmlNode styles = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(context.Document));
            // When the save left the workbook's formatting out, the default stylesheet it wrote has no differential formats.
            uint differentialFormatCount = XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.Style)
                ? 0u : (uint)XlsbStylesheetPartWriter.DifferentialFormats(styles).Count();
            var priorities = new HashSet<int>();
            var result = new List<XlsbGeneratedRecord>();
            foreach (OfficeXmlNode collection in collections) {
                OfficeXmlNode[] rules = collection.Children(OfficeXmlNamespaces.SpreadsheetML, "cfRule").ToList().ToArray();
                if (XlsbWorkbookMarkup.UnsupportedAttribute(collection, new[] { "sqref", "pivot" }) != null
                    || collection.Children().Count != rules.Length
                    || ExcelBinaryMarkup.HasUnsupportedFeatureContent(collection)) {
                    throw Refuse(sheetName, "Office 2010 extension or unknown conditional formatting content");
                }
                if (rules.Length == 0) continue;
                using (var begin = new MemoryStream()) {
                    XlsbPayloadWriter.WriteUInt32(begin, (uint)rules.Length);
                    XlsbPayloadWriter.WriteUInt32(begin, XlsbWorkbookMarkup.ReadBoolean(collection, "pivot") == true ? 1U : 0U);
                    XlsbPayloadWriter.WriteSqRfX(begin, collection.Attribute("sqref"), sheetName, "conditional formatting", MaximumRanges);
                    result.Add(new XlsbGeneratedRecord(BrtBeginConditionalFormatting, begin.ToArray()));
                }
                foreach (OfficeXmlNode rule in rules) {
                    int priority = XlsbWorkbookMarkup.ReadInt32(rule, "priority") ?? 0;
                    if (priority <= 0 || !priorities.Add(priority)) {
                        throw Refuse(sheetName, $"a rule priority of {priority}; priorities must be positive and unique on the worksheet");
                    }
                    AppendRule(result, rule, context, differentialFormatCount);
                }
                result.Add(new XlsbGeneratedRecord(BrtEndConditionalFormatting, Array.Empty<byte>()));
            }
            return result;
        }

        private static void AppendRule(List<XlsbGeneratedRecord> result, OfficeXmlNode rule, XlsbWorksheetFeatureContext context,
            uint differentialFormatCount) {
            string sheetName = context.Sheet.Name;
            if (rule.Children().ToList().Any(child => child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML
                || child.LocalName is not ("formula" or "colorScale" or "dataBar" or "iconSet"))) {
                throw Refuse(sheetName, "a rule with Office 2010 extensions (x14), which native XLSB generation does not write");
            }
            string type = rule.Attribute("type")
                ?? throw Refuse(sheetName, "a rule without a type");
            var formulas = new List<string>();
            foreach (OfficeXmlNode formula in rule.Children(OfficeXmlNamespaces.SpreadsheetML, "formula")) {
                if (ExcelBinaryMarkup.HasUnsupportedFormulaContent(formula)) {
                    throw Refuse(sheetName, "a formula with unsupported markup");
                }
                formulas.Add(formula.InnerText);
            }
            var allowed = new List<string> { "type", "priority", "stopIfTrue", "dxfId" };
            uint iType, template, parameter = 0;
            bool above = false, bottom = false, percent = false;
            string? text = null;
            int formulaCount;
            OfficeXmlNode visual = default;

            if (type == "cellIs") {
                string op = rule.Attribute("operator") ?? throw Refuse(sheetName, "a cellIs rule without an operator");
                int index = Array.IndexOf(CellOperators, op);
                if (index < 0) throw Refuse(sheetName, $"the cellIs operator '{op}'");
                (iType, template, parameter) = (TypeCellIs, TemplateExpression, (uint)index + 1);
                formulaCount = op == "between" || op == "notBetween" ? 2 : 1;
                allowed.Add("operator");
            } else if (type == "expression") {
                (iType, template, formulaCount) = (TypeExpression, TemplateFormula, 1);
            } else if (TextOperators.Any(item => item.Type == type)) {
                int index = Array.FindIndex(TextOperators, item => item.Type == type);
                if (rule.Attribute("operator") is string textOperator && textOperator != TextOperators[index].Operator) {
                    throw Refuse(sheetName, $"a {type} rule with operator '{textOperator}'");
                }
                text = rule.Attribute("text");
                if (string.IsNullOrEmpty(text) || text!.Length > 255) throw Refuse(sheetName, "a text rule whose text is empty or longer than 255 characters");
                (iType, template, parameter, formulaCount) = (TypeExpression, TemplateContainsText, (uint)index, 1);
                allowed.Add("operator");
                allowed.Add("text");
            } else if (type == "containsBlanks") {
                (iType, template, formulaCount) = (TypeExpression, TemplateContainsBlanks, 1);
            } else if (type == "notContainsBlanks") {
                (iType, template, formulaCount) = (TypeExpression, TemplateContainsNoBlanks, 1);
            } else if (type == "containsErrors") {
                (iType, template, formulaCount) = (TypeExpression, TemplateContainsErrors, 1);
            } else if (type == "notContainsErrors") {
                (iType, template, formulaCount) = (TypeExpression, TemplateContainsNoErrors, 1);
            } else if (type == "timePeriod") {
                string period = rule.Attribute("timePeriod") ?? throw Refuse(sheetName, "a timePeriod rule without a period");
                int periodIndex = Array.FindIndex(TimePeriods, item => item.Period == period);
                if (periodIndex < 0) throw Refuse(sheetName, $"the time period '{period}'");
                var entry = TimePeriods[periodIndex];
                (iType, template, parameter, formulaCount) = (TypeExpression, entry.Template, entry.Parameter, 1);
                allowed.Add("timePeriod");
            } else if (type == "uniqueValues") {
                (iType, template, formulaCount) = (TypeExpression, TemplateUniqueValues, 0);
            } else if (type == "duplicateValues") {
                (iType, template, formulaCount) = (TypeExpression, TemplateDuplicateValues, 0);
            } else if (type == "aboveAverage") {
                above = XlsbWorkbookMarkup.ReadBoolean(rule, "aboveAverage") ?? true;
                bool equal = XlsbWorkbookMarkup.ReadBoolean(rule, "equalAverage") ?? false;
                int deviations = XlsbWorkbookMarkup.ReadInt32(rule, "stdDev") ?? 0;
                if (deviations < 0 || deviations > 3) throw Refuse(sheetName, $"an average rule with {deviations} standard deviations; XLSB allows 0 to 3");
                if (equal && deviations != 0) {
                    throw Refuse(sheetName, "an average rule that combines equalAverage with standard deviations, which XLSB cannot express");
                }
                template = equal
                    ? above ? TemplateEqualAboveAverage : TemplateEqualBelowAverage
                    : above ? TemplateAboveAverage : TemplateBelowAverage;
                (iType, parameter, formulaCount) = (TypeExpression, (uint)deviations, 0);
                allowed.AddRange(new[] { "aboveAverage", "equalAverage", "stdDev" });
            } else if (type == "top10") {
                uint rank = XlsbWorkbookMarkup.ReadUInt32(rule, "rank") ?? 10U;
                percent = XlsbWorkbookMarkup.ReadBoolean(rule, "percent") ?? false;
                bottom = XlsbWorkbookMarkup.ReadBoolean(rule, "bottom") ?? false;
                if (percent ? rank > 100U : rank < 1U || rank > 1000U) {
                    throw Refuse(sheetName, $"a top/bottom rank of {rank}; XLSB allows 0 to 100 percent or 1 to 1000 items");
                }
                (iType, template, parameter, formulaCount) = (TypeFilter, TemplateFilter, rank, 0);
                allowed.AddRange(new[] { "rank", "percent", "bottom" });
            } else if (type == "colorScale") {
                (iType, template, formulaCount) = (TypeGradient, TemplateGradient, 0);
                visual = XlsbWorksheetMarkup.Child(rule, "colorScale");
            } else if (type == "dataBar") {
                (iType, template, formulaCount) = (TypeDataBar, TemplateDataBar, 0);
                visual = XlsbWorksheetMarkup.Child(rule, "dataBar");
            } else if (type == "iconSet") {
                (iType, template, formulaCount) = (TypeMultiState, TemplateMultiState, 0);
                visual = XlsbWorksheetMarkup.Child(rule, "iconSet");
            } else {
                throw Refuse(sheetName, $"the rule type '{type}'");
            }

            if (XlsbWorkbookMarkup.UnsupportedAttribute(rule, allowed.ToArray()) is string attribute) {
                throw Refuse(sheetName, $"the '{attribute}' attribute on a {type} rule");
            }
            bool isVisual = iType is TypeGradient or TypeDataBar or TypeMultiState;
            int visualChildren = rule.Children().ToList().Count(child => child.LocalName is "colorScale" or "dataBar" or "iconSet");
            if (isVisual ? visual.IsNone || visualChildren != 1 : visualChildren != 0) {
                throw Refuse(sheetName, $"a {type} rule with mismatched color scale, data bar or icon set content");
            }
            if (formulas.Count != formulaCount) {
                throw Refuse(sheetName, $"a {type} rule with {formulas.Count} formulas; XLSB stores {formulaCount}");
            }
            bool stopIfTrue = XlsbWorkbookMarkup.ReadBoolean(rule, "stopIfTrue") ?? false;
            uint differentialFormat = XlsbWorkbookMarkup.ReadUInt32(rule, "dxfId") ?? NoDifferentialFormat;
            if (isVisual) {
                if (stopIfTrue) throw Refuse(sheetName, $"stopIfTrue on a {type} rule");
                if (rule.HasAttribute("dxfId")) throw Refuse(sheetName, $"a differential format on a {type} rule");
            } else if (differentialFormat != NoDifferentialFormat && differentialFormat >= differentialFormatCount) {
                throw Refuse(sheetName, $"a rule that refers to missing differential format {differentialFormat}");
            }

            (int Row, int Column) anchor = FindAnchor(context.Sheet.Name, rule.Parent.Attribute("sqref"));
            byte[][] encoded = formulas
                .Select(formula => EncodeRuleFormula(context, formula, anchor))
                .ToArray();
            using (var payload = new MemoryStream()) {
                XlsbPayloadWriter.WriteUInt32(payload, iType);
                XlsbPayloadWriter.WriteUInt32(payload, template);
                XlsbPayloadWriter.WriteUInt32(payload, differentialFormat);
                XlsbPayloadWriter.WriteInt32(payload, XlsbWorkbookMarkup.ReadInt32(rule, "priority")!.Value);
                XlsbPayloadWriter.WriteUInt32(payload, parameter);
                XlsbPayloadWriter.WriteUInt32(payload, 0); // reserved1
                XlsbPayloadWriter.WriteUInt32(payload, 0); // reserved2
                ushort flags = 0;
                if (stopIfTrue) flags |= 0x0002;
                if (above) flags |= 0x0004;
                if (bottom) flags |= 0x0008;
                if (percent) flags |= 0x0010;
                XlsbPayloadWriter.WriteUInt16(payload, flags);
                for (int index = 0; index < 3; index++) {
                    // cbFmla1..3 only signal presence; each stores the rgce length of its formula.
                    XlsbPayloadWriter.WriteUInt32(payload, index < encoded.Length ? BitConverter.ToUInt32(encoded[index], 0) : 0U);
                }
                XlsbPayloadWriter.WriteNullableWideString(payload, text);
                foreach (byte[] formula in encoded) payload.Write(formula, 0, formula.Length);
                result.Add(new XlsbGeneratedRecord(BrtBeginCFRule, payload.ToArray()));
            }

            switch (visual.LocalName) {
                case "colorScale": AppendColorScale(result, visual, context); break;
                case "dataBar": AppendDataBar(result, visual, context); break;
                case "iconSet": AppendIconSet(result, visual, context); break;
            }
            result.Add(new XlsbGeneratedRecord(BrtEndCFRule, Array.Empty<byte>()));
        }

        private static void AppendColorScale(List<XlsbGeneratedRecord> result, OfficeXmlNode colorScale, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] values = colorScale.Children(OfficeXmlNamespaces.SpreadsheetML, "cfvo").ToList().ToArray();
            OfficeXmlNode[] colors = colorScale.Children(OfficeXmlNamespaces.SpreadsheetML, "color").ToList().ToArray();
            if (XlsbWorkbookMarkup.UnsupportedAttribute(colorScale, Array.Empty<string>()) != null || values.Length + colors.Length != colorScale.Children().Count
                || values.Length is < 2 or > 3 || colors.Length != values.Length) {
                throw Refuse(context.Sheet.Name, "a color scale that is not two or three value objects with one color each");
            }
            result.Add(new XlsbGeneratedRecord(BrtBeginColorScale, Array.Empty<byte>()));
            foreach (OfficeXmlNode value in values) result.Add(CreateValueObject(value, iconSet: false, context));
            foreach (OfficeXmlNode color in colors) result.Add(CreateColor(color, context.Sheet.Name));
            result.Add(new XlsbGeneratedRecord(BrtEndColorScale, Array.Empty<byte>()));
        }

        private static void AppendDataBar(List<XlsbGeneratedRecord> result, OfficeXmlNode dataBar, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] values = dataBar.Children(OfficeXmlNamespaces.SpreadsheetML, "cfvo").ToList().ToArray();
            OfficeXmlNode[] colors = dataBar.Children(OfficeXmlNamespaces.SpreadsheetML, "color").ToList().ToArray();
            if (XlsbWorkbookMarkup.UnsupportedAttribute(dataBar, new[] { "minLength", "maxLength", "showValue" }) != null
                || values.Length != 2 || colors.Length != 1 || dataBar.Children().Count != 3) {
                throw Refuse(context.Sheet.Name, "a data bar that is not two value objects and one color");
            }
            uint minimum = XlsbWorkbookMarkup.ReadUInt32(dataBar, "minLength") ?? 10U;
            uint maximum = XlsbWorkbookMarkup.ReadUInt32(dataBar, "maxLength") ?? 90U;
            if (minimum > maximum || maximum > 100U) throw Refuse(context.Sheet.Name, $"data bar lengths {minimum} to {maximum}");
            result.Add(new XlsbGeneratedRecord(BrtBeginDatabar, new[] {
                (byte)minimum, (byte)maximum, XlsbWorkbookMarkup.ReadBoolean(dataBar, "showValue") == false ? (byte)0 : (byte)1
            }));
            foreach (OfficeXmlNode value in values) result.Add(CreateValueObject(value, iconSet: false, context));
            result.Add(CreateColor(colors[0], context.Sheet.Name));
            result.Add(new XlsbGeneratedRecord(BrtEndDatabar, Array.Empty<byte>()));
        }

        private static void AppendIconSet(List<XlsbGeneratedRecord> result, OfficeXmlNode iconSet, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] values = iconSet.Children(OfficeXmlNamespaces.SpreadsheetML, "cfvo").ToList().ToArray();
            string set = iconSet.Attribute("iconSet") ?? "3TrafficLights1";
            int kpi = Array.IndexOf(IconSets, set);
            int expected = kpi < 0 ? -1 : kpi < 8 ? 3 : kpi < 13 ? 4 : 5;
            if (XlsbWorkbookMarkup.UnsupportedAttribute(iconSet, new[] { "iconSet", "showValue", "reverse", "percent" }) != null
                || XlsbWorkbookMarkup.ReadBoolean(iconSet, "percent") == false || values.Length != expected || iconSet.Children().Count != values.Length) {
                throw Refuse(context.Sheet.Name, "an icon set that does not match a built-in icon set and its value objects");
            }
            ushort flags = 0;
            if (XlsbWorkbookMarkup.ReadBoolean(iconSet, "showValue") == false) flags |= 0x0002; // fIcon: only the icon is shown.
            if (XlsbWorkbookMarkup.ReadBoolean(iconSet, "reverse") == true) flags |= 0x0004;    // fReverse
            using (var payload = new MemoryStream(6)) {
                XlsbPayloadWriter.WriteUInt32(payload, (uint)kpi);
                XlsbPayloadWriter.WriteUInt16(payload, flags);
                result.Add(new XlsbGeneratedRecord(BrtBeginIconSet, payload.ToArray()));
            }
            foreach (OfficeXmlNode value in values) result.Add(CreateValueObject(value, iconSet: true, context));
            result.Add(new XlsbGeneratedRecord(BrtEndIconSet, Array.Empty<byte>()));
        }

        private static XlsbGeneratedRecord CreateValueObject(OfficeXmlNode value, bool iconSet, XlsbWorksheetFeatureContext context) {
            string sheetName = context.Sheet.Name;
            if (value.FirstChild.Exists || XlsbWorkbookMarkup.UnsupportedAttribute(value, iconSet ? new[] { "type", "val", "gte" } : new[] { "type", "val" }) != null) {
                throw Refuse(sheetName, "a conditional formatting value object with extensions");
            }
            string kind = value.Attribute("type") ?? throw Refuse(sheetName, "a value object without a type");
            int index = Array.FindIndex(ValueObjectTypes, item => item.Type == kind);
            if (index < 0) throw Refuse(sheetName, $"the value object type '{kind}'");
            uint type = ValueObjectTypes[index].Value;
            double number = 0D;
            byte[]? formula = null;
            string? text = value.Attribute("val");
            if (type == 7) {
                if (string.IsNullOrEmpty(text)) throw Refuse(sheetName, "a formula value object without a formula");
                formula = EncodeValueObjectFormula(context, text!);
            } else if (type is 1 or 4 or 5) {
                if (string.IsNullOrEmpty(text)) throw Refuse(sheetName, $"a '{kind}' value object without a value");
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseFinite(text, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) {
                    formula = EncodeValueObjectFormula(context, text!);
                } else if (type != 1 && (number < 0D || number > 100D)) {
                    throw Refuse(sheetName, $"a percent value object of {text}; XLSB allows 0 to 100");
                }
            }
            using var payload = new MemoryStream();
            XlsbPayloadWriter.WriteUInt32(payload, type);
            XlsbPayloadWriter.WriteDouble(payload, number == 0D ? 0D : number); // an Xnum has no negative zero
            // fSaveGTE and fGTE only apply to icon sets; other value objects store zero, as Excel does.
            XlsbPayloadWriter.WriteUInt32(payload, iconSet ? 1U : 0U);
            XlsbPayloadWriter.WriteUInt32(payload, iconSet && XlsbWorkbookMarkup.ReadBoolean(value, "gte") != false ? 1U : 0U);
            if (formula == null) {
                XlsbPayloadWriter.WriteUInt32(payload, 0U);
            } else {
                XlsbPayloadWriter.WriteUInt32(payload, BitConverter.ToUInt32(formula, 0)); // cbFmla: the rgce length
                payload.Write(formula, 0, formula.Length);
            }
            return new XlsbGeneratedRecord(BrtCFVO, payload.ToArray());
        }

        // CFParsedFormula keeps relative references as PtgRefN/PtgAreaN offsets from the top-left cell of the first range.
        private static byte[] EncodeRuleFormula(XlsbWorksheetFeatureContext context, string formula, (int Row, int Column) anchor) {
            byte[] encoded = context.EncodeFormula(formula, "conditional formatting");
            byte[] tokens = Tokens(encoded);
            if (HasArrayConstant(tokens)) {
                throw Refuse(context.Sheet.Name, $"the formula '{formula}', because CFParsedFormula cannot hold array constants");
            }
            if (Biff12.XlsbRelativeReferenceTokens.HasSheetReferences(tokens)) {
                throw Refuse(context.Sheet.Name, $"the formula '{formula}', which refers to another sheet (an Office 2010 extension in XLSB)");
            }
            Biff12.XlsbRelativeReferenceTokens.ToOffsets(tokens, anchor.Row, anchor.Column);
            Buffer.BlockCopy(tokens, 0, encoded, 4, tokens.Length);
            return encoded;
        }

        // CFVOParsedFormula (MS-XLSB 2.5.98.7) holds no relative or other-sheet references.
        private static byte[] EncodeValueObjectFormula(XlsbWorksheetFeatureContext context, string formula) {
            byte[] encoded = context.EncodeFormula(formula, "conditional formatting value object");
            byte[] tokens = Tokens(encoded);
            if (HasArrayConstant(tokens)) {
                throw Refuse(context.Sheet.Name, $"the value object formula '{formula}', because CFVOParsedFormula cannot hold array constants");
            }
            if (Biff12.XlsbRelativeReferenceTokens.HasRelativeReferences(tokens) || Biff12.XlsbRelativeReferenceTokens.HasSheetReferences(tokens)) {
                throw Refuse(context.Sheet.Name, $"the value object formula '{formula}', which must use absolute references on the same sheet");
            }
            return encoded;
        }

        // PtgArray (MS-XLSB 2.5.98.23) is 0x20, 0x40 or 0x60; CFParsedFormula and CFVOParsedFormula prohibit it.
        private static bool HasArrayConstant(byte[] tokens) {
            bool found = false;
            Biff12.XlsbFormulaTokenScanner.Visit(tokens, 0, tokens.Length, (offset, token, operand) => {
                if (token is 0x20 or 0x40 or 0x60) found = true;
            });
            return found;
        }

        private static byte[] Tokens(byte[] encoded) {
            int length = checked((int)BitConverter.ToUInt32(encoded, 0));
            var tokens = new byte[length];
            Buffer.BlockCopy(encoded, 4, tokens, 0, length);
            return tokens;
        }

        internal static (int Row, int Column) FindAnchor(string sheetName, string? references) {
            string first = (references ?? string.Empty).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? string.Empty;
            if (!XlsbPayloadWriter.TryParseRange(first, out int row, out int column, out _, out _)) {
                throw Refuse(sheetName, $"the range '{references}'");
            }
            return (row - 1, column - 1);
        }

        private static XlsbGeneratedRecord CreateColor(OfficeXmlNode color, string sheetName) {
            if (color.FirstChild.Exists || XlsbWorkbookMarkup.UnsupportedAttribute(color, new[] { "auto", "indexed", "rgb", "theme", "tint" }) != null) {
                throw Refuse(sheetName, "a conditional formatting color with extensions");
            }
            using var payload = new MemoryStream(8);
            XlsbStylesheetPartWriter.WriteColor(payload, color);
            return new XlsbGeneratedRecord(BrtColor, payload.ToArray());
        }

        private static NotSupportedException Refuse(string sheetName, string description) =>
            new NotSupportedException($"Native XLSB generation cannot encode conditional formatting on worksheet '{sheetName}': {description}.");
    }
}

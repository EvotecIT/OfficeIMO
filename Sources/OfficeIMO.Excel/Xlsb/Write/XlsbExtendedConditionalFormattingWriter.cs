using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Styles;
using Ordinary = OfficeIMO.Excel.Xlsb.Write.XlsbWorksheetConditionalFormattingWriter;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Encodes the Excel 2010 conditional formatting of a worksheet as a CONDITIONALFORMATTINGS collection (MS-XLSB 2.4.35,
    /// 2.4.36, 2.4.24, 2.4.29, 2.4.44, 2.4.92): rules that refer to other sheets, custom icons and the full data bar settings.
    /// </summary>
    internal static class XlsbExtendedConditionalFormattingWriter {
        internal const string ElementName = "conditionalFormattings";
        internal const int BrtBeginConditionalFormattings = 1135, BrtEndConditionalFormattings = 1136;
        internal const int BrtBeginConditionalFormatting14 = 1046, BrtEndConditionalFormatting14 = 1047;
        internal const int BrtBeginCFRule14 = 1048, BrtEndCFRule14 = 1049;
        internal const int BrtCFVO14 = 1050, BrtBeginDatabar14 = 1051, BrtBeginIconSet14 = 1052, BrtColor14 = 1055, BrtCFIcon = 1112;
        internal const int BrtEndIconSet14 = 1155, BrtEndDatabar14 = 1156, BrtBeginColorScale14 = 1157, BrtEndColorScale14 = 1158;
        internal const int BrtCFRuleExt = 1146;
        internal const uint NoDifferentialFormat = 0xFFFFFFFFU, NoIcons = 0xFFFFFFFFU;
        internal static readonly string[] Directions = { "context", "leftToRight", "rightToLeft" };
        internal static readonly string[] AxisPositions = { "automatic", "middle", "none" };

        /// <param name="context">The worksheet.</param>
        /// <param name="links">Receives the ids of the rules that extend an ordinary data bar.</param>
        internal static IReadOnlyList<XlsbGeneratedRecord> Create(XlsbWorksheetFeatureContext context, ICollection<Guid> links) {
            OfficeXmlNode worksheet = context.WorksheetMarkup;
            ILookup<bool, OfficeXmlNode> ordinary = worksheet.Children(OfficeXmlNamespaces.SpreadsheetML, "conditionalFormatting").ToList()
                .SelectMany(static collection => collection.Children(OfficeXmlNamespaces.SpreadsheetML, "cfRule").ToList())
                .ToLookup(rule => Ordinary.NeedsExtendedForm(rule, context));
            var priorities = new HashSet<int>(ordinary[false].Select(static rule => XlsbWorkbookMarkup.ReadInt32(rule, "priority") ?? 0));
            // An ordinary data bar of which an Excel 2010 rule holds the other settings joins that rule.
            var bars = new Dictionary<Guid, OfficeXmlNode>();
            var converted = new List<OfficeXmlNode>();
            var formats = new Lazy<OfficeXmlNode[]>(() => XlsbStylesheetPartWriter.DifferentialFormats(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(context.Document))).ToArray());
            foreach (OfficeXmlNode rule in ordinary[true]) {
                if (TryReadLink(rule.Child(OfficeXmlNamespaces.SpreadsheetML, "extLst"), out Guid? link)) bars[link!.Value] = rule;
                else converted.Add(Convert(rule, context, formats));
            }
            var result = new List<XlsbGeneratedRecord>();
            foreach (OfficeXmlNode collection in XlsbFutureRecord.Groups(XlsbWorksheetMarkup.Child(worksheet, "extLst"), ElementName)
                .SelectMany(static collections => collections.Children().ToList())) {
                WriteCollection(result, collection, context, priorities, links, bars);
            }
            if (bars.Count != 0) throw Ordinary.Refuse(context.Sheet.Name, "a data bar whose Excel 2010 settings are missing");
            foreach (OfficeXmlNode collection in converted) WriteCollection(result, collection, context, priorities, links, bars);
            if (result.Count == 0) return result;
            result.InsertRange(0, new[] { XlsbFutureRecord.Begin2010, Empty(BrtBeginConditionalFormattings) });
            result.Add(Empty(BrtEndConditionalFormattings));
            result.Add(XlsbFutureRecord.End);
            return result;
        }

        private static void WriteCollection(List<XlsbGeneratedRecord> result, OfficeXmlNode collection, XlsbWorksheetFeatureContext context,
            HashSet<int> priorities, ICollection<Guid> links, Dictionary<Guid, OfficeXmlNode> bars) {
            string sheetName = context.Sheet.Name;
            OfficeXmlNode[] rules = XlsbFutureRecord.Children(collection, "cfRule").ToArray();
            string? references = XlsbFutureRecord.ReadText(collection, "sqref");
            if (!collection.Is(XlsbFutureRecord.Excel2010, "conditionalFormatting") || collection.Children().Count != rules.Length + (references == null ? 0 : 1)
                || XlsbWorkbookMarkup.UnsupportedAttribute(collection, new[] { "pivot" }) != null || ExcelBinaryMarkup.HasUnsupportedFeatureContent(collection)) {
                throw Ordinary.Refuse(sheetName, "unknown content in an Excel 2010 collection");
            }
            if (rules.Length == 0) return;
            using (var begin = new MemoryStream()) {
                XlsbFutureRecord.WriteHeader(begin, references ?? string.Empty, sheetName, "conditional formatting");
                XlsbPayloadWriter.WriteUInt32(begin, (uint)rules.Length);
                XlsbPayloadWriter.WriteUInt32(begin, XlsbWorkbookMarkup.ReadBoolean(collection, "pivot") == true ? 1U : 0U);
                result.Add(new XlsbGeneratedRecord(BrtBeginConditionalFormatting14, begin.ToArray()));
            }
            (int Row, int Column) anchor = Ordinary.FindAnchor(sheetName, references);
            foreach (OfficeXmlNode rule in rules) {
                bool joins = Guid.TryParse(rule.Attribute("id"), out Guid id) && !rule.HasAttribute("priority") && bars.ContainsKey(id);
                WriteRule(result, joins ? JoinDataBar(rule, bars[id]) : rule, anchor, context, priorities, links);
                if (joins) bars.Remove(id);
            }
            result.Add(Empty(BrtEndConditionalFormatting14));
        }

        #region Ordinary rules that refer to other sheets

        /// <summary>Restates an ordinary rule as an Excel 2010 collection, which holds its format and formulas in elements.</summary>
        private static OfficeXmlNode Convert(OfficeXmlNode rule, XlsbWorksheetFeatureContext context, Lazy<OfficeXmlNode[]> formats) {
            // In a tree of its own, because the worksheet would keep it as long as it is open.
            OfficeXmlNode collection = OfficeXmlNode.None.CreateElement(XlsbFutureRecord.Excel2010, "conditionalFormatting", "x14");
            CopyAttributes(rule.Parent, collection, "sqref");
            collection.SetAttribute("pivot", null); // The pivot table can't name a rule in this form.
            OfficeXmlNode target = XlsbFutureRecord.Append2010(collection, "cfRule");
            CopyAttributes(rule, target, "dxfId");
            // Excel gives each of these rules an id. The priority is unique on the sheet, so the same workbook always gets the same ids.
            target.SetAttribute("id", new Guid(XlsbWorkbookMarkup.ReadInt32(rule, "priority") ?? 0, 0, 0x4000, 0x80, 0, 0, 0, 0, 0, 0, 1).ToString("B").ToUpperInvariant());
            foreach (OfficeXmlNode child in rule.Children()) {
                if (child.LocalName == "formula") XlsbFutureRecord.AppendText(target, "f", child.InnerText);
                else ConvertVisual(child, target);
            }
            if (XlsbWorkbookMarkup.ReadUInt32(rule, "dxfId") is uint index) {
                if (index >= formats.Value.Length) throw Ordinary.Refuse(context.Sheet.Name, $"a rule that refers to missing differential format {index}");
                if (context.ExtensionFormats?.IsPartial(index) == true) throw Ordinary.Refuse(context.Sheet.Name, "a rule with a format that could not be read completely");
                OfficeXmlNode copy = XlsbFutureRecord.Append2010(target, "dxf");
                foreach (OfficeXmlNode part in formats.Value[index].Children()) copy.Append(part);
            }
            XlsbFutureRecord.AppendText(collection, "sqref", rule.Parent.Attribute("sqref") ?? string.Empty);
            return collection;
        }

        private static void ConvertVisual(OfficeXmlNode visual, OfficeXmlNode rule) {
            OfficeXmlNode target = XlsbFutureRecord.Append2010(rule, visual.LocalName);
            CopyAttributes(visual, target);
            if (visual.LocalName == "dataBar") {
                // An ordinary data bar has no axis and shows negative numbers like the others.
                target.SetAttribute("axisPosition", "none");
                target.SetAttribute("negativeBarColorSameAsPositive", "1");
            }
            foreach (OfficeXmlNode part in visual.Children()) {
                bool threshold = part.LocalName == "cfvo";
                OfficeXmlNode copy = XlsbFutureRecord.Append2010(target, threshold || visual.LocalName != "dataBar" ? part.LocalName : "fillColor");
                CopyAttributes(part, copy, threshold ? "val" : null);
                if (threshold && part.Attribute("val") is string value) XlsbFutureRecord.AppendText(copy, "f", value);
            }
        }

        /// <summary>Completes an Excel 2010 data bar with the priority and color that it otherwise takes from the ordinary one.</summary>
        private static OfficeXmlNode JoinDataBar(OfficeXmlNode extended, OfficeXmlNode ordinary) {
            OfficeXmlNode rule = OfficeXmlNode.None.CreateElement(XlsbFutureRecord.Excel2010, "conditionalFormatting", "x14").Append(extended), bar = rule.Child(XlsbFutureRecord.Excel2010, "dataBar");
            rule.SetAttribute("priority", ordinary.Attribute("priority"));
            OfficeXmlNode color = ordinary.Child(OfficeXmlNamespaces.SpreadsheetML, "dataBar").Child(OfficeXmlNamespaces.SpreadsheetML, "color");
            if (bar.Exists && color.Exists && bar.Child(XlsbFutureRecord.Excel2010, "fillColor").IsNone) {
                CopyAttributes(color, XlsbFutureRecord.Append2010(bar, "fillColor"));
            }
            return rule;
        }

        private static void CopyAttributes(OfficeXmlNode source, OfficeXmlNode target, string? except = null) {
            foreach (OfficeXmlAttribute attribute in source.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && attribute.LocalName != except) target.SetAttribute(attribute.LocalName, attribute.Value);
            }
        }

        #endregion

        private static void WriteRule(List<XlsbGeneratedRecord> result, OfficeXmlNode rule, (int Row, int Column) anchor, XlsbWorksheetFeatureContext context,
            HashSet<int> priorities, ICollection<Guid> links) {
            string sheetName = context.Sheet.Name;
            foreach (OfficeXmlNode child in rule.Children()) {
                bool known = child.NamespaceUri == XlsbFutureRecord.Excel2010 ? child.LocalName is "colorScale" or "dataBar" or "iconSet" or "dxf"
                    : child.Is(ExcelSheet.ExcelFormulaNamespace, "f");
                if (!known) throw Ordinary.Refuse(sheetName, $"'{child.LocalName}' in an Excel 2010 rule");
            }
            string[] formulas = XlsbFutureRecord.Children(rule, "f", ExcelSheet.ExcelFormulaNamespace).Select(static formula => formula.InnerText).ToArray();
            Ordinary.RuleSettings settings;
            if (formulas.Length == 2 && Array.Exists(Ordinary.TextOperators, item => item.Type == rule.Attribute("type"))) {
                // The second formula says which text or cell the first one looks for. The record only has room for a text, so a
                // rule that looks for the text of a cell becomes the formula rule that it amounts to.
                Array.Resize(ref formulas, 1);
                settings = !string.IsNullOrEmpty(rule.Attribute("text")) ? Ordinary.Describe(rule, 1, sheetName) : new Ordinary.RuleSettings {
                    Type = Ordinary.TypeExpression, Template = Ordinary.TemplateFormula, StopIfTrue = XlsbWorkbookMarkup.ReadBoolean(rule, "stopIfTrue") ?? false
                };
            } else {
                settings = Ordinary.Describe(rule, formulas.Length, sheetName);
            }

            Guid? id = rule.Attribute("id") is not string text ? null : Guid.TryParse(text, out Guid parsed) ? parsed
                : throw Ordinary.Refuse(sheetName, $"the rule id '{text}'");
            int priority = XlsbWorkbookMarkup.ReadInt32(rule, "priority") ?? -1;
            bool extends = !rule.HasAttribute("priority");
            if (extends) {
                // Without a priority a rule only adds settings to the ordinary data bar that names its id.
                if (settings.Type != Ordinary.TypeDataBar || id == null) throw Ordinary.Refuse(sheetName, "an Excel 2010 rule without a priority");
                links.Add(id.Value);
            } else if (priority <= 0 || !priorities.Add(priority)) {
                throw Ordinary.Refuse(sheetName, $"a rule priority of {priority}; priorities must be positive and unique on the worksheet");
            }
            OfficeXmlNode format = rule.Child(XlsbFutureRecord.Excel2010, "dxf");
            if (format.Exists && settings.Visual.Exists) throw Ordinary.Refuse(sheetName, $"a differential format on a {settings.Visual.LocalName} rule");
            uint differentialFormat = extends ? 0U : NoDifferentialFormat;
            XlsbGeneratedRecord? ownFormat = null;
            if (format.Exists && !extends) {
                differentialFormat = (context.ExtensionFormats ?? throw Ordinary.Refuse(sheetName, "a rule format without a style table")).GetOrAdd(format, out ownFormat);
            }

            byte[][] encoded = formulas.Select(formula => Ordinary.EncodeRuleFormula(context, formula, anchor, otherSheets: true)).ToArray();
            using (var payload = new MemoryStream()) {
                XlsbFutureRecord.WriteHeader(payload, formulas: encoded);
                Ordinary.WriteSettings(payload, settings, differentialFormat, priority, encoded);
                XlsbPayloadWriter.WriteUInt32(payload, 0U); // unused1
                payload.Write((id ?? Guid.Empty).ToByteArray(), 0, 16);
                XlsbPayloadWriter.WriteUInt32(payload, id == null ? 0U : 1U);
                XlsbPayloadWriter.WriteNullableWideString(payload, settings.Text);
                result.Add(new XlsbGeneratedRecord(BrtBeginCFRule14, payload.ToArray()));
            }
            if (ownFormat != null) {
                // The format follows its rule, one in number.
                result.Add(Blank(XlsbDifferentialFormatCodec.BrtBeginDXFs, new byte[] { 1, 0, 0, 0 }));
                result.Add(Blank(XlsbDifferentialFormatCodec.BrtDXF, ownFormat.Payload));
                result.Add(Empty(XlsbDifferentialFormatCodec.BrtEndDXFs));
            }
            switch (settings.Visual.LocalName) {
                case "colorScale": WriteColorScale(result, settings.Visual, context); break;
                case "dataBar": WriteDataBar(result, settings.Visual, extends, context); break;
                case "iconSet": WriteIconSet(result, settings.Visual, context); break;
            }
            result.Add(Empty(BrtEndCFRule14));
        }

        private static void WriteColorScale(List<XlsbGeneratedRecord> result, OfficeXmlNode scale, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] values = Values(scale), colors = XlsbFutureRecord.Children(scale, "color").ToArray();
            if (values.Length is < 2 or > 3 || colors.Length != values.Length || scale.Children().Count != values.Length * 2 || scale.HasAttributes) {
                throw Ordinary.Refuse(context.Sheet.Name, "a color scale that is not two or three value objects with one color each");
            }
            result.Add(Empty(BrtBeginColorScale14));
            foreach (OfficeXmlNode value in values) result.Add(Ordinary.CreateValueObject(value, iconSet: false, context));
            foreach (OfficeXmlNode color in colors) result.Add(Color(color, context));
            result.Add(Empty(BrtEndColorScale14));
        }

        private static void WriteDataBar(List<XlsbGeneratedRecord> result, OfficeXmlNode bar, bool extends, XlsbWorksheetFeatureContext context) {
            string sheetName = context.Sheet.Name;
            OfficeXmlNode[] values = Values(bar);
            var fields = new XlsbRecordFields(bar);
            DataBar(fields);
            byte[] settings = fields.Complete();
            if (values.Length != 2 || settings[0] > settings[1] || settings[1] > 100
                || bar.Children().ToList().Any(static child => child.NamespaceUri != XlsbFutureRecord.Excel2010
                    || child.LocalName is not ("cfvo" or "fillColor" or "borderColor" or "negativeFillColor" or "negativeBorderColor" or "axisColor"))) {
                throw Ordinary.Refuse(sheetName, "a data bar that is not two value objects with colors");
            }
            result.Add(Blank(BrtBeginDatabar14, settings));
            foreach (OfficeXmlNode value in values) result.Add(Ordinary.CreateValueObject(value, iconSet: false, context));
            foreach (string name in DataBarColors(settings, extends)) {
                OfficeXmlNode color = bar.Child(XlsbFutureRecord.Excel2010, name);
                if (color.Exists) result.Add(Color(color, context));
                // Excel starts a data bar with red negative bars and a black axis.
                else if (name is "negativeFillColor") result.Add(Blank(BrtColor14, new byte[] { 0x05, 0, 0, 0, 0xFF, 0, 0, 0xFF }));
                else if (name is "axisColor") result.Add(Blank(BrtColor14, new byte[] { 0x05, 0, 0, 0, 0, 0, 0, 0xFF }));
                else throw Ordinary.Refuse(sheetName, $"a data bar without '{name}'");
            }
            result.Add(Empty(BrtEndDatabar14));
        }

        /// <summary>The settings of a data bar, behind the header of its record.</summary>
        internal static void DataBar(XlsbRecordFields fields) {
            fields.Number("minLength", 1, 10);
            fields.Number("maxLength", 1, 90);
            fields.BooleanCode("showValue", 8, true, whenFalse: 0U, whenTrue: 1U);
            fields.Choice("direction", 1, Directions, "context");
            fields.Choice("axisPosition", 1, AxisPositions, "automatic");
            fields.Flag("border", false);
            fields.Flag("gradient", true);
            fields.NotFlag("negativeBarColorSameAsPositive", false);
            fields.NotFlag("negativeBarBorderColorSameAsPositive", true);
            fields.Unused(12);
        }

        /// <summary>The colors that follow a data bar with the given settings, in order.</summary>
        internal static IEnumerable<string> DataBarColors(byte[] settings, bool extends) {
            int flags = settings[5];
            if (!extends) yield return "fillColor";
            if ((flags & 0x1) != 0) yield return "borderColor";
            if ((flags & 0x4) != 0) yield return "negativeFillColor";
            if ((flags & 0x9) == 0x9) yield return "negativeBorderColor";
            if (settings[4] != 2) yield return "axisColor";
        }

        private static void WriteIconSet(List<XlsbGeneratedRecord> result, OfficeXmlNode set, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode[] values = Values(set), icons = XlsbFutureRecord.Children(set, "cfIcon").ToArray();
            bool custom = XlsbWorkbookMarkup.ReadBoolean(set, "custom") == true;
            int code = Array.IndexOf(Ordinary.IconSets, set.Attribute("iconSet") ?? "3TrafficLights1");
            if (XlsbWorkbookMarkup.UnsupportedAttribute(set, new[] { "iconSet", "showValue", "reverse", "percent", "custom" }) != null
                || XlsbWorkbookMarkup.ReadBoolean(set, "percent") == false || code < 0 || values.Length != IconCount((uint)code)
                || icons.Length != (custom ? values.Length : 0) || set.Children().Count != values.Length + icons.Length) {
                throw Ordinary.Refuse(context.Sheet.Name, "an icon set that does not match its value objects and icons");
            }
            using (var payload = new MemoryStream()) {
                XlsbPayloadWriter.WriteUInt32(payload, (uint)code);
                XlsbPayloadWriter.WriteUInt16(payload, (ushort)((custom ? 1 : 0) | (XlsbWorkbookMarkup.ReadBoolean(set, "showValue") == false ? 2 : 0)
                    | (XlsbWorkbookMarkup.ReadBoolean(set, "reverse") == true ? 4 : 0)));
                result.Add(Blank(BrtBeginIconSet14, payload.ToArray()));
            }
            foreach (OfficeXmlNode value in values) result.Add(Ordinary.CreateValueObject(value, iconSet: true, context));
            foreach (OfficeXmlNode icon in icons) {
                string? name = icon.Attribute("iconSet");
                uint source = name == "NoIcons" ? NoIcons : unchecked((uint)Array.IndexOf(Ordinary.IconSets, name));
                uint index = source == NoIcons ? NoIcons : XlsbWorkbookMarkup.ReadUInt32(icon, "iconId") ?? 0U;
                if (source == NoIcons ? name != "NoIcons" : index >= IconCount(source)) throw Ordinary.Refuse(context.Sheet.Name, $"the icon {index} of '{name}'");
                using var payload = new MemoryStream();
                XlsbPayloadWriter.WriteUInt32(payload, source);
                XlsbPayloadWriter.WriteUInt32(payload, index);
                result.Add(Blank(BrtCFIcon, payload.ToArray()));
            }
            result.Add(Empty(BrtEndIconSet14));
        }

        internal static int IconCount(uint set) => Ordinary.IconSets[set][0] - '0';

        private static OfficeXmlNode[] Values(OfficeXmlNode visual) => XlsbFutureRecord.Children(visual, "cfvo").ToArray();

        private static XlsbGeneratedRecord Color(OfficeXmlNode color, XlsbWorksheetFeatureContext context) =>
            Blank(BrtColor14, Ordinary.CreateColor(color, context.Sheet.Name).Payload);

        #region Links from ordinary rules

        /// <summary>The records that connect an ordinary data bar rule to its Excel 2010 settings.</summary>
        internal static IEnumerable<XlsbGeneratedRecord> CreateLink(Guid id) =>
            new[] { XlsbFutureRecord.Begin2010, Blank(BrtCFRuleExt, id.ToByteArray()), XlsbFutureRecord.End };

        /// <summary>Reads the extension list of an ordinary rule; false when it holds more than the id of an Excel 2010 rule.</summary>
        internal static bool TryReadLink(OfficeXmlNode extensions, out Guid? id) {
            id = null;
            if (!extensions.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst") || extensions.Children().Count != 1) return false;
            OfficeXmlNode extension = extensions.FirstChild, value = extension.FirstChild;
            if (!string.Equals(extension.Attribute("uri"), ExcelExtensionUris.ConditionalFormattingLink, StringComparison.OrdinalIgnoreCase) || extension.Children().Count != 1
                || !value.Is(XlsbFutureRecord.Excel2010, "id") || !Guid.TryParse(value.InnerText, out Guid parsed)) return false;
            id = parsed;
            return true;
        }

        #endregion

        private static XlsbGeneratedRecord Empty(int type) => new(type, Array.Empty<byte>());

        // A header without ranges or formulas (FRTBlank) and the fields behind it.
        private static XlsbGeneratedRecord Blank(int type, byte[]? fields = null) {
            var payload = new byte[4 + (fields?.Length ?? 0)];
            fields?.CopyTo(payload, 4);
            return new XlsbGeneratedRecord(type, payload);
        }
    }
}

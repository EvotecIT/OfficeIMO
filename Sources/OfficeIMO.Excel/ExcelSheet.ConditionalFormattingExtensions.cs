using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal const string Office2010ConditionalFormattingExtensionUri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}";

        private bool ClearOffice2010ConditionalFormattingCore(string? a1Range) {
            List<OfficeXmlNode> existing = ReadConditionalFormattingOwners()
                .Where(owner => owner.Extended).Select(owner => owner.Owner).ToList();
            if (existing.Count == 0) return false;
            if (string.IsNullOrWhiteSpace(a1Range)) {
                foreach (OfficeXmlNode owner in existing) RemoveConditionalRuleOwner(owner, extended: true);
            } else {
                RemoveOffice2010ConditionalFormattingOverlap(ParseReferenceArgument(a1Range!));
            }
            CleanupEmptyConditionalFormattingOwners();
            return existing.Count != ReadConditionalFormattingOwners().Count(owner => owner.Extended);
        }

        private static void RemoveConditionalRuleOwner(OfficeXmlNode owner, bool extended) {
            foreach (OfficeXmlNode rule in ReadConditionalRuleChildren(owner, extended).ToList()) rule.RemoveKeepingLeadingMarkup();
            if (owner.Children().ToList().All(child => extended && child.Is(ExcelFormulaNamespace, "sqref"))) {
                owner.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
            }
        }

        private ExcelConditionalFormattingInfo ReadOffice2010ConditionalFormattingInfo(OfficeXmlNode rule, string range,
            OfficeXmlNode worksheetStyles, ExcelPartRef workbook) {
            if (worksheetStyles.IsNone) worksheetStyles = ExcelDocument.ReadWorkbookStyles(workbook);
            OfficeXmlNode differential = rule.Child(Spreadsheet2010Namespace, "dxf");
            OfficeXmlNode colorScale = rule.Child(Spreadsheet2010Namespace, "colorScale");
            OfficeXmlNode dataBar = rule.Child(Spreadsheet2010Namespace, "dataBar");
            OfficeXmlNode iconSet = rule.Child(Spreadsheet2010Namespace, "iconSet");
            OfficeXmlNode pattern = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(differential, "fill"), "patternFill");
            OfficeXmlNode font = ExcelStylesheet.StyleCollection(differential, "font");
            OfficeXmlNode palette = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(worksheetStyles, "colors"), "indexedColors");
            OfficeXmlNode? scheme = null;
            OfficeXmlNode ColorScheme() => scheme ??= ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root);
            string? ResolveColor(OfficeXmlNode color) => ExcelThemeColorResolver.Resolve(color, ColorScheme, palette);
            string? BarColor(string name) => dataBar.Child(Spreadsheet2010Namespace, name).Attribute("rgb");

            OfficeXmlNode owner = FindConditionalRuleOwner(rule);
            var info = new ExcelConditionalFormattingInfo {
                Source = ExcelConditionalFormattingSource.Office2010Extension,
                ExtensionId = rule.Attribute("id"),
                OwnerSheet = this,
                OwnerContainer = owner,
                BackingRule = rule,
                HasPreservedUnknownMarkup = HasUnprojectedConditionalFormattingMarkup(rule, owner),
                Range = range,
                Type = NormalizeConditionalFormatType(rule.Attribute("type")),
                Operator = NormalizeConditionalFormatOperator(rule.Attribute("operator")),
                Text = rule.Attribute("text"),
                TimePeriod = NormalizeConditionalTimePeriod(rule.Attribute("timePeriod")),
                Priority = rule.Int32Attribute("priority") ?? 0,
                StopIfTrue = rule.BooleanAttribute("stopIfTrue") ?? false,
                DifferentialFillColorArgb = ResolveColor(ExcelStylesheet.StyleCollection(pattern, "fgColor"))
                    ?? ResolveColor(ExcelStylesheet.StyleCollection(pattern, "bgColor")),
                DifferentialFontColorArgb = ResolveColor(ExcelStylesheet.StyleCollection(font, "color")),
                DifferentialFontBold = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "b")),
                DifferentialFontItalic = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "i")),
                DifferentialFontStrikethrough = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "strike")),
                DifferentialFontUnderlineStyle = ReadDifferentialUnderline(ExcelStylesheet.StyleCollection(font, "u")),
                DifferentialFontName = ExcelStylesheet.StyleCollection(font, "name").Attribute("val"),
                DifferentialFontSize = ExcelStylesheet.StyleCollection(font, "sz").DoubleAttribute("val") is double fontSize ? OfficeLength.Points(fontSize) : null,
                DifferentialBorder = RemoveDifferentialColorOnlyBorderSides(
                    BuildBorderSnapshot(ExcelStylesheet.StyleCollection(differential, "border"), ResolveColor)),
                Formulas = rule.Children().ToList().Where(formula => formula.Is(ExcelFormulaNamespace, "f")).Select(formula => formula.InnerText).ToArray(),
                ColorScaleColors = ConditionalChildren(colorScale, "color", extended: true).Select(color => color.Attribute("rgb") ?? string.Empty).ToArray(),
                ColorScaleThresholds = ReadConditionalThresholds(colorScale, extended: true),
                DataBarColor = BarColor("fillColor"),
                DataBarThresholds = ReadConditionalThresholds(dataBar, extended: true),
                DataBarShowValue = dataBar.BooleanAttribute("showValue") ?? true,
                DataBarMinimumLength = dataBar.UInt32Attribute("minLength"),
                DataBarMaximumLength = dataBar.UInt32Attribute("maxLength"),
                DataBarBorder = dataBar.BooleanAttribute("border"),
                DataBarGradient = dataBar.BooleanAttribute("gradient"),
                DataBarDirection = dataBar.Attribute("direction"),
                DataBarAxisPosition = dataBar.Attribute("axisPosition"),
                DataBarNegativeColorSameAsPositive = dataBar.BooleanAttribute("negativeBarColorSameAsPositive"),
                DataBarNegativeBorderColorSameAsPositive = dataBar.BooleanAttribute("negativeBarBorderColorSameAsPositive"),
                DataBarBorderColor = BarColor("borderColor"),
                DataBarNegativeColor = BarColor("negativeFillColor"),
                DataBarNegativeBorderColor = BarColor("negativeBorderColor"),
                DataBarAxisColor = BarColor("axisColor"),
                IconSet = NormalizeConditionalIconSetName(iconSet.Attribute("iconSet")),
                IconSetShowValue = iconSet.BooleanAttribute("showValue") ?? true,
                IconSetReverse = iconSet.BooleanAttribute("reverse") ?? false,
                IconSetPercent = iconSet.BooleanAttribute("percent"),
                IconSetCustom = iconSet.BooleanAttribute("custom"),
                IconSetThresholds = ReadConditionalIconThresholds(iconSet, extended: true),
                CustomIcons = ConditionalChildren(iconSet, "cfIcon", extended: true).Select(icon => new ExcelConditionalFormatIcon {
                    IconSet = NormalizeConditionalIconSetName(icon.Attribute("iconSet")) ?? string.Empty,
                    IconId = icon.UInt32Attribute("iconId") ?? 0U
                }).ToArray(),
                TopBottomRank = rule.UInt32Attribute("rank"),
                TopBottomBottom = rule.BooleanAttribute("bottom") ?? false,
                TopBottomPercent = rule.BooleanAttribute("percent") ?? false,
                AboveAverageAbove = rule.BooleanAttribute("aboveAverage") ?? true,
                AboveAverageEqual = rule.BooleanAttribute("equalAverage") ?? false,
                AboveAverageStdDev = rule.Int32Attribute("stdDev")
            };
            CaptureConditionalFormattingProjectionSignatures(info);
            return info;
        }

        private static string NormalizeConditionalFormatType(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            if (string.Equals(value, "cellIs", StringComparison.OrdinalIgnoreCase)) return "CellIs";
            if (string.Equals(value, "expression", StringComparison.OrdinalIgnoreCase)) return "Expression";
            if (string.Equals(value, "colorScale", StringComparison.OrdinalIgnoreCase)) return "ColorScale";
            if (string.Equals(value, "dataBar", StringComparison.OrdinalIgnoreCase)) return "DataBar";
            if (string.Equals(value, "iconSet", StringComparison.OrdinalIgnoreCase)) return "IconSet";
            if (string.Equals(value, "top10", StringComparison.OrdinalIgnoreCase)) return "Top10";
            if (string.Equals(value, "uniqueValues", StringComparison.OrdinalIgnoreCase)) return "UniqueValues";
            if (string.Equals(value, "duplicateValues", StringComparison.OrdinalIgnoreCase)) return "DuplicateValues";
            if (string.Equals(value, "containsText", StringComparison.OrdinalIgnoreCase)) return "ContainsText";
            if (string.Equals(value, "notContainsText", StringComparison.OrdinalIgnoreCase)) return "NotContainsText";
            if (string.Equals(value, "beginsWith", StringComparison.OrdinalIgnoreCase)) return "BeginsWith";
            if (string.Equals(value, "endsWith", StringComparison.OrdinalIgnoreCase)) return "EndsWith";
            if (string.Equals(value, "containsBlanks", StringComparison.OrdinalIgnoreCase)) return "ContainsBlanks";
            if (string.Equals(value, "notContainsBlanks", StringComparison.OrdinalIgnoreCase)) return "NotContainsBlanks";
            if (string.Equals(value, "containsErrors", StringComparison.OrdinalIgnoreCase)) return "ContainsErrors";
            if (string.Equals(value, "notContainsErrors", StringComparison.OrdinalIgnoreCase)) return "NotContainsErrors";
            if (string.Equals(value, "timePeriod", StringComparison.OrdinalIgnoreCase)) return "TimePeriod";
            if (string.Equals(value, "aboveAverage", StringComparison.OrdinalIgnoreCase)) return "AboveAverage";
            return value!;
        }

        private static string? NormalizeConditionalFormatOperator(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return null;
            return char.ToUpperInvariant(value![0]) + value.Substring(1);
        }

        private static string? NormalizeConditionalTimePeriod(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return null;
            return char.ToUpperInvariant(value![0]) + value.Substring(1);
        }

        private static IReadOnlyList<ExcelConditionalFormatThreshold> ReadConditionalThresholds(OfficeXmlNode visual, bool extended) =>
            ConditionalChildren(visual, "cfvo", extended).Select(node => new ExcelConditionalFormatThreshold {
                Type = node.Attribute("type") ?? string.Empty,
                Value = ReadThresholdValue(node, extended)
            }).ToArray();

        private static IReadOnlyList<ExcelConditionalIconSetThreshold> ReadConditionalIconThresholds(OfficeXmlNode visual, bool extended) =>
            ConditionalChildren(visual, "cfvo", extended).Select(node => new ExcelConditionalIconSetThreshold {
                Type = node.Attribute("type") ?? string.Empty,
                Value = ReadThresholdValue(node, extended),
                GreaterThanOrEqual = node.BooleanAttribute("gte") ?? true
            }).ToArray();

        private static string? ReadThresholdValue(OfficeXmlNode node, bool extended) {
            if (!extended) return node.Attribute("val");
            OfficeXmlNode formula = node.Child(ExcelFormulaNamespace, "f");
            return formula.Exists ? formula.InnerText : null;
        }

        private static bool HasUnprojectedConditionalFormattingMarkup(OfficeXmlNode rule, OfficeXmlNode container) {
            if (HasUnknownConditionalAttributes(rule) || HasUnknownConditionalAttributes(container)
                || FindRuleExtension(rule).Exists || FindRuleExtension(container).Exists) return true;
            foreach (OfficeXmlNode child in container.Children()) {
                if (IsUnknownConditionalMarkup(child)) return true;
            }
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(rule.FirstChild);
            while (pending.Count != 0) {
                OfficeXmlNode node = pending.Pop();
                if (node.IsNone) continue;
                if (IsUnknownConditionalMarkup(node)) return true;
                if (node.NextSibling.Exists) pending.Push(node.NextSibling);
                if (node.FirstChild.Exists) pending.Push(node.FirstChild);
            }
            return false;
        }
    }
}

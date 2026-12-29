using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal const string Office2010ConditionalFormattingExtensionUri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}";

        private bool ClearOffice2010ConditionalFormattingCore(string? a1Range, bool rebaseFormulas) {
            List<OfficeXmlNode> existing = ReadConditionalFormattingOwners()
                .Where(owner => owner.Extended).Select(owner => owner.Owner).ToList();
            if (existing.Count == 0) return false;
            if (string.IsNullOrWhiteSpace(a1Range)) {
                foreach (OfficeXmlNode owner in existing) RemoveConditionalRuleOwner(owner, extended: true);
            } else {
                RemoveOffice2010ConditionalFormattingOverlap(ParseReferenceArgument(a1Range!), rebaseFormulas);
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

        private ExcelConditionalFormat ReadOffice2010ConditionalFormattingInfo(OfficeXmlNode rule, string range,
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
            OfficeColor? BarColor(string name) => ExcelColor.TryFromArgb(dataBar.Child(Spreadsheet2010Namespace, name).Attribute("rgb"));

            OfficeXmlNode owner = FindConditionalRuleOwner(rule);
            var info = new ExcelConditionalFormat {
                Source = ExcelConditionalFormattingSource.Office2010Extension,
                ExtensionId = rule.Attribute("id"),
                OwnerSheet = this,
                OwnerContainer = owner,
                BackingRule = rule,
                HasPreservedUnknownMarkup = HasUnprojectedConditionalFormattingMarkup(rule, owner),
                Range = range,
                Text = rule.Attribute("text"),
                Priority = rule.Int32Attribute("priority") ?? 0,
                StopIfTrue = rule.BooleanAttribute("stopIfTrue") ?? false,
                DifferentialFillColor = ExcelColor.TryFromArgb(ResolveColor(ExcelStylesheet.StyleCollection(pattern, "bgColor"))
                    ?? ResolveColor(ExcelStylesheet.StyleCollection(pattern, "fgColor"))),
                DifferentialFontColor = ExcelColor.TryFromArgb(ResolveColor(ExcelStylesheet.StyleCollection(font, "color"))),
                DifferentialFontBold = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "b")),
                DifferentialFontItalic = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "i")),
                DifferentialFontStrikethrough = ReadDifferentialBoolean(ExcelStylesheet.StyleCollection(font, "strike")),
                DifferentialFontUnderlineStyle = ReadDifferentialUnderline(ExcelStylesheet.StyleCollection(font, "u")),
                DifferentialFontName = ExcelStylesheet.StyleCollection(font, "name").Attribute("val"),
                DifferentialFontSize = ExcelStylesheet.StyleCollection(font, "sz").DoubleAttribute("val") is double fontSize ? OfficeLength.Points(fontSize) : null,
                DifferentialNumberFormat = ReadDifferentialNumberFormat(ExcelStylesheet.StyleCollection(differential, "numFmt")),
                DifferentialBorder = RemoveDifferentialColorOnlyBorderSides(
                    BuildBorderSnapshot(ExcelStylesheet.StyleCollection(differential, "border"), ResolveColor)),
                Formulas = rule.Children().ToList().Where(formula => formula.Is(ExcelFormulaNamespace, "f")).Select(formula => formula.InnerText).ToArray(),
                ColorScaleColors = ConditionalChildren(colorScale, "color", extended: true).Select(color => ExcelColor.TryFromArgb(color.Attribute("rgb"))).ToArray(),
                ColorScaleThresholds = ReadConditionalThresholds(colorScale, extended: true),
                DataBarColor = BarColor("fillColor"),
                DataBarThresholds = ReadConditionalThresholds(dataBar, extended: true),
                DataBarShowValue = dataBar.BooleanAttribute("showValue") ?? true,
                DataBarMinimumLength = dataBar.UInt32Attribute("minLength"),
                DataBarMaximumLength = dataBar.UInt32Attribute("maxLength"),
                DataBarBorder = dataBar.BooleanAttribute("border"),
                DataBarGradient = dataBar.BooleanAttribute("gradient"),
                DataBarDirection = ParseConditionalToken<ExcelDataBarDirection>(dataBar.Attribute("direction"), out _),
                DataBarAxisPosition = ParseConditionalToken<ExcelDataBarAxisPosition>(dataBar.Attribute("axisPosition"), out _),
                DataBarNegativeColorSameAsPositive = dataBar.BooleanAttribute("negativeBarColorSameAsPositive"),
                DataBarNegativeBorderColorSameAsPositive = dataBar.BooleanAttribute("negativeBarBorderColorSameAsPositive"),
                DataBarBorderColor = BarColor("borderColor"),
                DataBarNegativeColor = BarColor("negativeFillColor"),
                DataBarNegativeBorderColor = BarColor("negativeBorderColor"),
                DataBarAxisColor = BarColor("axisColor"),
                IconSetShowValue = iconSet.BooleanAttribute("showValue") ?? true,
                IconSetReverse = iconSet.BooleanAttribute("reverse") ?? false,
                IconSetPercent = iconSet.BooleanAttribute("percent"),
                IconSetCustom = iconSet.BooleanAttribute("custom"),
                IconSetThresholds = ReadConditionalIconThresholds(iconSet, extended: true),
                CustomIcons = ConditionalChildren(iconSet, "cfIcon", extended: true).Select(icon => new ExcelConditionalFormatIcon {
                    IconSet = ParseConditionalIconSet(icon.Attribute("iconSet"), out _) ?? ExcelIconSet.NoIcons,
                    IconId = icon.UInt32Attribute("iconId") ?? 0U
                }).ToArray(),
                TopBottomRank = rule.UInt32Attribute("rank"),
                TopBottomBottom = rule.BooleanAttribute("bottom") ?? false,
                TopBottomPercent = rule.BooleanAttribute("percent") ?? false,
                AboveAverageAbove = rule.BooleanAttribute("aboveAverage") ?? true,
                AboveAverageEqual = rule.BooleanAttribute("equalAverage") ?? false,
                AboveAverageStdDev = rule.Int32Attribute("stdDev")
            };
            ReadConditionalFormattingTokens(info, rule, iconSet);
            CaptureConditionalFormattingProjectionSignatures(info);
            return info;
        }

        /// <summary>Projects the rule's enumerated tokens, keeping any token the enums cannot represent for write-back.</summary>
        private static void ReadConditionalFormattingTokens(ExcelConditionalFormat info, OfficeXmlNode rule, OfficeXmlNode iconSet) {
            info.Type = ParseConditionalToken<ExcelConditionalFormatType>(rule.Attribute("type"), out string? type);
            info.UnrecognizedTypeToken = type;
            info.Operator = ParseConditionalToken<ExcelConditionalFormattingOperator>(rule.Attribute("operator"), out string? op);
            info.UnrecognizedOperatorToken = op;
            info.TimePeriod = ParseConditionalToken<ExcelConditionalTimePeriod>(rule.Attribute("timePeriod"), out string? period);
            info.UnrecognizedTimePeriodToken = period;
            info.IconSet = ParseConditionalIconSet(iconSet.Attribute("iconSet"), out string? icons);
            info.UnrecognizedIconSetToken = icons;
        }

        /// <summary>Parses a token whose enum member name matches it case-insensitively; returns the raw token when it does not.</summary>
        private static T? ParseConditionalToken<T>(string? value, out string? unrecognized) where T : struct, Enum {
            unrecognized = null;
            if (string.IsNullOrWhiteSpace(value)) return null;
            string token = value!.Trim();
            if (Enum.TryParse(token, ignoreCase: true, out T parsed)
                // TryParse also accepts any number.
                && Enum.IsDefined(typeof(T), parsed)
                && string.Equals(token, parsed.ToString(), StringComparison.OrdinalIgnoreCase)) return parsed;
            unrecognized = value;
            return null;
        }

        private static ExcelIconSet? ParseConditionalIconSet(string? value, out string? unrecognized) {
            unrecognized = null;
            if (string.IsNullOrWhiteSpace(value)) return null;
            string token = value!.Trim();
            string name = token[0] switch {
                '3' => "Three" + token.Substring(1),
                '4' => "Four" + token.Substring(1),
                '5' => "Five" + token.Substring(1),
                _ => token
            };
            ExcelIconSet? parsed = ParseConditionalToken<ExcelIconSet>(name, out _);
            if (!parsed.HasValue) unrecognized = value;
            return parsed;
        }

        private static IReadOnlyList<ExcelConditionalFormatThreshold> ReadConditionalThresholds(OfficeXmlNode visual, bool extended) =>
            ConditionalChildren(visual, "cfvo", extended).Select(node => new ExcelConditionalFormatThreshold {
                Type = ReadThresholdType(node),
                Value = ReadThresholdValue(node, extended)
            }).ToArray();

        private static IReadOnlyList<ExcelConditionalIconSetThreshold> ReadConditionalIconThresholds(OfficeXmlNode visual, bool extended) =>
            ConditionalChildren(visual, "cfvo", extended).Select(node => new ExcelConditionalIconSetThreshold {
                Type = ReadThresholdType(node),
                Value = ReadThresholdValue(node, extended),
                GreaterThanOrEqual = node.BooleanAttribute("gte") ?? true
            }).ToArray();

        private static ExcelConditionalFormatThresholdType ReadThresholdType(OfficeXmlNode node) =>
            ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(node.Attribute("type") ?? string.Empty, out ExcelConditionalFormatThresholdType type)
                ? type
                : ExcelConditionalFormatThresholdType.Number;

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

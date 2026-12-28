using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string ConditionalFormattingLinkExtensionUri = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";

        /// <summary>The id of the Office 2010 rule that holds further settings of an ordinary rule, such as those of a data bar.</summary>
        internal static string? ReadConditionalFormattingLink(ExcelConditionalFormat rule) {
            foreach (OfficeXmlNode extension in rule.BackingRule.Child(WorksheetMarkup, "extLst").Children(WorksheetMarkup, "ext")) {
                OfficeXmlNode id = extension.Child(Spreadsheet2010Namespace, "id");
                if (id.Exists) return id.InnerText.Trim();
            }
            return null;
        }

        /// <summary>The colors that a color scale or data bar of this sheet shows, with those of the theme and the palette resolved.</summary>
        internal IReadOnlyDictionary<string, IReadOnlyList<OfficeColor?>> ResolveConditionalFormattingColors(ExcelConditionalFormat rule) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode palette = ExcelStylesheet.StyleCollection(
                ExcelStylesheet.StyleCollection(ExcelDocument.ReadWorkbookStyles(workbook), "colors"), "indexedColors");
            bool extended = rule.Source == ExcelConditionalFormattingSource.Office2010Extension;
            OfficeXmlNode visual = ConditionalChild(rule.BackingRule, rule.TypeToken ?? string.Empty, extended);
            return visual.Children().ToList().Where(static child => child.LocalName.EndsWith("olor", StringComparison.Ordinal))
                .GroupBy(static child => child.LocalName, StringComparer.Ordinal).ToDictionary(static group => group.Key,
                    group => (IReadOnlyList<OfficeColor?>)group.Select(color => ExcelColor.TryFromArgb(ExcelThemeColorResolver.Resolve(color,
                        () => ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root), palette))).ToArray(), StringComparer.Ordinal);
        }

        /// <summary>
        /// Adds a data bar the way Excel stores one: an ordinary rule that every version reads, and an Office 2010 rule with the
        /// settings that only newer versions know.
        /// </summary>
        internal void AddConditionalDataBar(ExcelConditionalFormat definition) {
            definition.Source = ExcelConditionalFormattingSource.Office2010Extension;
            ExcelConditionalFormat extended = AddConditionalFormattingRule(definition);
            ExcelConditionalFormat ordinary = AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = definition.Range,
                Type = ExcelConditionalFormatType.DataBar,
                Priority = definition.Priority,
                DataBarColor = definition.DataBarColor,
                DataBarShowValue = definition.DataBarShowValue,
                DataBarMinimumLength = definition.DataBarMinimumLength,
                DataBarMaximumLength = definition.DataBarMaximumLength,
                DataBarThresholds = definition.DataBarThresholds.Select(static threshold => new ExcelConditionalFormatThreshold {
                    Type = threshold.Type switch {
                        ExcelConditionalFormatThresholdType.AutoMinimum => ExcelConditionalFormatThresholdType.Minimum,
                        ExcelConditionalFormatThresholdType.AutoMaximum => ExcelConditionalFormatThresholdType.Maximum,
                        _ => threshold.Type
                    },
                    Value = threshold.Value
                }).ToArray()
            });
            WriteLockWorksheetPreparationOnly(() => {
                // Without a priority of its own the Office 2010 rule counts as a part of the ordinary one.
                extended.BackingRule.SetAttribute("priority", null);
                OfficeXmlNode link = AppendConditionalMarkup(AppendConditionalMarkup(ordinary.BackingRule, "extLst"), "ext");
                link.SetAttribute("uri", ConditionalFormattingLinkExtensionUri);
                link.Append(link.CreateElement(Spreadsheet2010Namespace, "id", "x14")).SetInnerText(extended.ExtensionId!);
                Persistence.LastConditionalFormattingPriority = 0;
            });
        }
    }
}

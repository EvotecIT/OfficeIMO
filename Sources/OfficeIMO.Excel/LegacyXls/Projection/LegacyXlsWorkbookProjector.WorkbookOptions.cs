using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection;

internal static partial class LegacyXlsWorkbookProjector {
    private const int Main = OfficeXmlNamespaces.SpreadsheetML;

    private static void ProjectWorkbookOptions(LegacyXlsWorkbook workbook, ExcelDocument document) {
        string? display = workbook.HiddenObjectsMode switch {
            0 => "all",
            1 => "placeholders",
            2 => "none",
            _ => null
        };
        if (workbook.SaveBackup == null && workbook.DoNotSaveExternalLinkValues == null && display == null
            && workbook.HideBordersForInactiveTables == null && !workbook.HasRefreshAllMarker
            && !workbook.RemovesPersonalInformation) {
            return;
        }

        OfficeXmlNode properties = GetOrCreateWorkbookProperties(ExcelPartRef.Workbook(document).Root);
        if (workbook.SaveBackup.HasValue) properties.SetBooleanAttribute("backupFile", workbook.SaveBackup);
        if (workbook.DoNotSaveExternalLinkValues.HasValue) properties.SetBooleanAttribute("saveExternalLinkValues", !workbook.DoNotSaveExternalLinkValues.Value);
        if (display != null) properties.SetAttribute("showObjects", display);
        if (workbook.HideBordersForInactiveTables.HasValue) properties.SetBooleanAttribute("showBorderUnselectedTables", !workbook.HideBordersForInactiveTables.Value);
        if (workbook.RemovesPersonalInformation) properties.SetBooleanAttribute("filterPrivacy", true);
        if (workbook.HasRefreshAllMarker) properties.SetBooleanAttribute("refreshAllConnections", true);
    }

    private static OfficeXmlNode GetOrCreateWorkbookProperties(OfficeXmlNode workbook) {
        OfficeXmlNode properties = workbook.Child(Main, "workbookPr");
        if (properties.Exists) return properties;

        properties = workbook.CreateElement(Main, "workbookPr");
        OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
        return properties;
    }

    private static void ProjectCalculationSettings(LegacyXlsWorkbook workbook, ExcelDocument document) {
        LegacyXlsCalculationSettings settings = workbook.CalculationSettings;
        if (settings.Records.Count == 0) return;

        OfficeXmlNode root = ExcelPartRef.Workbook(document).Root;
        OfficeXmlNode properties = root.Child(Main, "calcPr");
        if (properties.IsNone) {
            properties = root.CreateElement(Main, "calcPr");
            OpenXmlWorkbookElementOrder.InsertInOrder(root, properties);
        }

        if (settings.Mode.HasValue) {
            properties.SetAttribute("calcMode", settings.Mode.Value switch {
                LegacyXlsCalculationMode.Manual => "manual",
                LegacyXlsCalculationMode.AutomaticExceptTables => "autoNoTable",
                _ => "auto"
            });
        }

        if (settings.IterationCount is >= 0) properties.SetUInt32Attribute("iterateCount", (uint)settings.IterationCount.Value);
        if (settings.FullPrecision.HasValue) properties.SetBooleanAttribute("fullPrecision", settings.FullPrecision);
        if (settings.A1ReferenceMode.HasValue) properties.SetAttribute("refMode", settings.A1ReferenceMode.Value ? "A1" : "R1C1");
        if (settings.Delta is double delta && delta >= 0d && !double.IsInfinity(delta)) properties.SetDoubleAttribute("iterateDelta", delta);
        if (settings.IterationEnabled.HasValue) properties.SetBooleanAttribute("iterate", settings.IterationEnabled);
        if (settings.RecalculateBeforeSave.HasValue) properties.SetBooleanAttribute("calcOnSave", settings.RecalculateBeforeSave);
    }
}

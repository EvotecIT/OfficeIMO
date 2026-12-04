using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const uint MaxExcelRowIndex = 1_048_575U;
        private const uint MaxExcelColumnIndex = 16_383U;
        private const int PrintNamespace = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>Maintains print metadata, normalizing break entries only during an explicit workbook repair.</summary>
        internal void CleanupPrintArtifacts(bool repairPageBreaks = false) {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            CleanPrintBreaks(worksheet.Child(PrintNamespace, "rowBreaks"), (uint)ExcelA1.MaxRows, MaxExcelColumnIndex, repairPageBreaks);
            CleanPrintBreaks(worksheet.Child(PrintNamespace, "colBreaks"), (uint)ExcelA1.MaxColumns, MaxExcelRowIndex, repairPageBreaks);

            OfficeXmlNode printOptions = worksheet.Child(PrintNamespace, "printOptions");
            if (!printOptions.HasAttributes) printOptions.Remove();

            OfficeXmlNode margins = worksheet.Child(PrintNamespace, "pageMargins");
            if (margins.Exists) {
                NormalizePrintMargin(margins, "left", 0.7D);
                NormalizePrintMargin(margins, "right", 0.7D);
                NormalizePrintMargin(margins, "top", 0.75D);
                NormalizePrintMargin(margins, "bottom", 0.75D);
                NormalizePrintMargin(margins, "header", 0.3D);
                NormalizePrintMargin(margins, "footer", 0.3D);
            }

            OfficeXmlNode setup = worksheet.Child(PrintNamespace, "pageSetup");
            if (ReadLayoutUInt32(setup, "scale") is uint scale && (scale < 10U || scale > 400U)) {
                setup.SetUInt32Attribute("scale", 100U);
            }
        }

        private static void CleanPrintBreaks(OfficeXmlNode container, uint maxId, uint defaultMax, bool repair) {
            if (container.IsNone) return;
            if (repair) {
                var seenIds = new HashSet<uint>();
                foreach (OfficeXmlNode pageBreak in container.Children(PrintNamespace, "brk").ToList()) {
                    if (ReadLayoutUInt32(pageBreak, "id") is not uint id || id > maxId || !seenIds.Add(id)) {
                        pageBreak.Remove();
                        continue;
                    }

                    uint min = ReadLayoutUInt32(pageBreak, "min") ?? 0U;
                    uint max = ReadLayoutUInt32(pageBreak, "max") ?? defaultMax;
                    if (min > defaultMax || max > defaultMax || min > max) {
                        min = 0U;
                        max = defaultMax;
                    }
                    pageBreak.SetUInt32Attribute("min", min);
                    pageBreak.SetUInt32Attribute("max", max);
                    pageBreak.SetBooleanAttribute("man", true);
                }
            }

            uint count = 0, manual = 0;
            foreach (OfficeXmlNode pageBreak in container.Children(PrintNamespace, "brk")) {
                count++;
                if (ReadLayoutBoolean(pageBreak, "man")) manual++;
            }
            if (count == 0 && container.FirstChild.IsNone) {
                container.Remove();
                return;
            }
            container.SetUInt32Attribute("count", count);
            container.SetUInt32Attribute("manualBreakCount", manual);
        }

        private static void NormalizePrintMargin(OfficeXmlNode margins, string name, double fallback) {
            if (ReadLayoutDouble(margins, name) is not double value || double.IsNaN(value) || double.IsInfinity(value) || value < 0D) {
                margins.SetDoubleAttribute(name, fallback);
            }
        }
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsWritePreflight {
        private const int Main = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>Validates the workbook and returns the stylesheet snapshot used by the BIFF writer.</summary>
        internal static OfficeXmlNode ThrowIfUnsupported(
            ExcelDocument document,
            IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsWriter.SharedStringLookup sharedStrings,
            LegacyXlsFontTable fontTable,
            LegacyXlsFormulaNameIndex formulaNameIndex) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(sheets);
            ArgumentNullException.ThrowIfNull(fontTable);
            ArgumentNullException.ThrowIfNull(formulaNameIndex);

            ExcelPartRef workbookPart = ExcelPartRef.Workbook(document);
            OfficeXmlNode workbook = workbookPart.Root;
            if (document.InspectSignatures().HasSignatures) {
                ThrowUnsupported("digital signatures");
            }

            if (!SupportsWorkbookPackageParts(workbookPart, out string? workbookPackageReason)) {
                ThrowUnsupported(workbookPackageReason ?? "workbook package parts");
            }

            if (!SupportsWorkbookSingletonElements(workbook, out string? workbookSingletonReason)) {
                ThrowUnsupported(workbookSingletonReason ?? "workbook singleton elements");
            }

            if (!SupportsCustomWorkbookViews(workbook, out string? customWorkbookViewReason)) {
                ThrowUnsupported(customWorkbookViewReason ?? "custom workbook views");
            }

            if (!LegacyXlsDefinedNameWriter.SupportsWorkbookDefinedNames(document, sheets, formulaNameIndex, out string? definedNameReason)) {
                ThrowUnsupported(definedNameReason ?? "defined names, named ranges, print areas, or print titles");
            }

            if (!SupportsWorkbookProtection(workbook, out string? workbookProtectionReason)) {
                ThrowUnsupported(workbookProtectionReason ?? "workbook protection");
            }

            if (!SupportsWriteReservation(workbook, out string? writeReservationReason)) {
                ThrowUnsupported(writeReservationReason ?? "write-reservation metadata");
            }

            if (!SupportsWorkbookCalculationProperties(ExcelPartRef.Workbook(document).Root, out string? workbookCalculationReason)) {
                ThrowUnsupported(workbookCalculationReason ?? "workbook calculation properties");
            }

            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document));
            if (!LegacyXlsWriter.SupportsWorkbookTableStyles(stylesheet, out string? tableStyleReason)) {
                ThrowUnsupported(tableStyleReason ?? "table styles");
            }

            if (HasChildWithChildren(workbook, "extLst", "ext")) {
                ThrowUnsupported("workbook extension metadata");
            }

            for (int i = 0; i < sheets.Count; i++) {
                ThrowIfUnsupported(sheets[i], i, sharedStrings, fontTable, formulaNameIndex);
            }
            return stylesheet;
        }

        internal static void ThrowIfUnsupported(
            ExcelSheet sheet,
            int sheetIndex,
            LegacyXlsWriter.SharedStringLookup sharedStrings,
            LegacyXlsFontTable fontTable,
            LegacyXlsFormulaNameIndex formulaNameIndex) {
            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(sheet);
            OfficeXmlNode worksheet = worksheetPart.Root;
            if (worksheet.IsNone) {
                return;
            }

            if (!LegacyXlsCommentWriter.SupportsCommentDrawingSheetIndex(sheetIndex)
                && worksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments).Root
                    .Child(Main, "commentList").Child(Main, "comment").Exists) {
                ThrowUnsupported(sheet, "comments beyond the BIFF8 drawing identifier limit");
            }

            if (!SupportsWorksheetSingletonElements(worksheet, out string? singletonElementReason)) {
                ThrowUnsupported(sheet, singletonElementReason ?? "worksheet singleton elements");
            }

            if (!LegacyXlsAutoFilterWriter.SupportsWorksheetAutoFilter(sheet, out string? autoFilterReason)) {
                ThrowUnsupported(sheet, autoFilterReason ?? "AutoFilter");
            }

            if (!LegacyXlsHyperlinkWriter.SupportsWorksheetHyperlinks(sheet, out string? hyperlinkReason)) {
                ThrowUnsupported(sheet, hyperlinkReason ?? "hyperlinks");
            }

            if (!LegacyXlsDataValidationWriter.SupportsWorksheetDataValidations(sheet, sheetIndex, formulaNameIndex, out string? dataValidationReason)) {
                ThrowUnsupported(sheet, dataValidationReason ?? "data validation");
            }

            if (!LegacyXlsConditionalFormattingWriter.SupportsWorksheetConditionalFormatting(sheet, sheetIndex, formulaNameIndex, out string? conditionalFormattingReason)) {
                ThrowUnsupported(sheet, conditionalFormattingReason ?? "conditional formatting");
            }

            ExcelSheet.ExcelHeaderFooterInfo headerFooter = sheet.GetHeaderFooter();
            if (headerFooter.HeaderHasPicturePlaceholder || headerFooter.FooterHasPicturePlaceholder) {
                ThrowUnsupported(sheet, "header or footer images");
            }

            if (!SupportsHeaderFooterText(headerFooter, out string? headerFooterReason)) {
                ThrowUnsupported(sheet, headerFooterReason ?? "header or footer text");
            }

            if (!SupportsWorksheetPrinterSettings(worksheetPart, out string? printerSettingsReason)) {
                ThrowUnsupported(sheet, printerSettingsReason ?? "printer settings");
            }

            if (!SupportsWorksheetManualPageBreaks(sheet, out string? pageBreakReason)) {
                ThrowUnsupported(sheet, pageBreakReason ?? "manual page breaks");
            }

            if (!SupportsWorksheetPackageParts(worksheetPart, out string? worksheetPackageReason)) {
                ThrowUnsupported(sheet, worksheetPackageReason ?? "worksheet package parts");
            }

            if (!SupportsWorksheetViewModes(worksheet, out string? viewReason)) {
                ThrowUnsupported(sheet, viewReason ?? "worksheet view modes");
            }

            if (!SupportsWorksheetPanes(worksheet, out string? paneReason)) {
                ThrowUnsupported(sheet, paneReason ?? "worksheet panes");
            }

            if (!LegacyXlsSortWriter.SupportsWorksheetSortState(sheet, out string? sortReason)) {
                ThrowUnsupported(sheet, sortReason ?? "sort states");
            }

            ValidateWorksheetCells(sheet, sharedStrings, fontTable);

            if (HasChildWithChildren(worksheet, "tableParts", "tablePart")) {
                ThrowUnsupported(sheet, "tables");
            }

            OfficeXmlNode sheetProtection = worksheet.Child(Main, "sheetProtection");
            if (sheetProtection.Exists && !IsSupportedSheetProtection(sheetProtection, out string? sheetProtectionReason)) {
                ThrowUnsupported(sheet, sheetProtectionReason ?? "worksheet protection permission exceptions");
            }

            if (!LegacyXlsProtectedRangeWriter.SupportsWorksheetProtectedRanges(sheet, out string? protectedRangeReason)) {
                ThrowUnsupported(sheet, protectedRangeReason ?? "protected ranges");
            }

            if (!LegacyXlsIgnoredErrorWriter.SupportsWorksheetIgnoredErrors(sheet, out string? ignoredErrorReason)) {
                ThrowUnsupported(sheet, ignoredErrorReason ?? "ignored errors");
            }

            if (!LegacyXlsCellWatchWriter.SupportsWorksheetCellWatches(sheet, out string? cellWatchReason)) {
                ThrowUnsupported(sheet, cellWatchReason ?? "cell watches");
            }

            if (!LegacyXlsScenarioWriter.SupportsWorksheetScenarios(sheet, out string? scenarioReason)) {
                ThrowUnsupported(sheet, scenarioReason ?? "worksheet scenarios");
            }

            if (!LegacyXlsDataConsolidationWriter.SupportsWorksheetDataConsolidation(sheet, out string? dataConsolidationReason)) {
                ThrowUnsupported(sheet, dataConsolidationReason ?? "data consolidation");
            }

            if (HasSparklineMetadata(worksheet)) {
                ThrowUnsupported(sheet, "sparklines");
            }

            if (HasWorksheetExtensionsOtherThanDataValidations(worksheet)) {
                ThrowUnsupported(sheet, "worksheet extension metadata");
            }

            if (!SupportsWorksheetMetadataElements(worksheet, out string? worksheetMetadataReason)) {
                ThrowUnsupported(sheet, worksheetMetadataReason ?? "worksheet metadata");
            }

            if (worksheetPart.FirstPartOfKind(ExcelPartKind.Table).Exists) {
                ThrowUnsupported(sheet, "tables");
            }

            if (!LegacyXlsCommentWriter.SupportsWorksheetComments(sheet, fontTable, out string? commentReason)) {
                ThrowUnsupported(sheet, commentReason ?? "comments");
            }

            if (worksheetPart.FirstPartOfKind(ExcelPartKind.Drawings).Exists) {
                ThrowUnsupported(sheet, "drawings, images, or charts");
            }
        }

        private static void ValidateWorksheetCells(ExcelSheet sheet,
            LegacyXlsWriter.SharedStringLookup sharedStrings, LegacyXlsFontTable fontTable) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode data = LegacyXlsWriter.ReadWorksheetGrid(sheet);
            foreach (OfficeXmlNode row in data.Children(spreadsheet, "row")) {
                foreach (OfficeXmlNode cell in row.Children(spreadsheet, "c")) {
                    ValidateCellScalars(sheet, cell);
                    if (!LegacyXlsRichTextCellWriter.TryGetCellRichTextRuns(cell, sharedStrings, fontTable, out _, out _, out string? reason)) {
                        ThrowUnsupported(sheet, reason ?? "rich-text cells");
                    }
                }
            }
        }

        internal static void ValidateCellScalars(ExcelSheet sheet, OfficeXmlNode cell) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            for (OfficeXmlNode scalar = cell.FirstChild; scalar.Exists; scalar = scalar.NextSibling) {
                if (scalar.NamespaceId != spreadsheet || scalar.LocalName is not ("v" or "f")) continue;
                if (!HasUnsupportedMarkup(scalar)) continue;
                string kind = scalar.LocalName == "v" ? "value" : "formula";
                string address = LegacyXlsWriter.ReadCellReference(cell) ?? "an implicit cell address";
                ThrowUnsupported(sheet, $"child markup in the cell {kind} at {address}");
            }

            static bool HasUnsupportedMarkup(OfficeXmlNode scalar) {
                if (scalar.FirstChild.Exists) return true;
                return ExcelBinaryMarkup.HasUnsupportedScalarContent(scalar);
            }
        }

        private static void ThrowUnsupported(ExcelSheet sheet, string feature) {
            ThrowUnsupported($"{feature} on worksheet '{sheet.Name}'");
        }

        private static void ThrowUnsupported(string feature) {
            throw new NotSupportedException($"Native XLS saving does not yet support {feature}. Save as .xlsx or remove this feature before saving as .xls.");
        }

        internal static bool SupportsWorkbookPackageParts(ExcelPartRef workbookPart, out string? reason) {
            reason = null;
            if (HasPart(workbookPart, ExcelPartKind.VbaProject)) {
                reason = "VBA projects or macros";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.CustomXml)) {
                reason = "custom XML parts";
                return false;
            }

            if (workbookPart.HasDataPartReferences) {
                reason = "data part relationships";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.WorkbookPeople)) {
                reason = "threaded comments";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.Chartsheet)
                || HasPart(workbookPart, ExcelPartKind.DialogSheet)
                || HasPart(workbookPart, ExcelPartKind.MacroSheet)
                || HasPart(workbookPart, ExcelPartKind.InternationalMacroSheet)) {
                reason = "unsupported sheet types";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.PivotCacheDefinition)
                || workbookPart.Root.Child(Main, "pivotCaches").Child(Main, "pivotCache").Exists) {
                reason = "PivotTables";
                return false;
            }

            if (!LegacyXlsExternSheetTable.SupportsDeclaredExternalWorkbookLinks(workbookPart, out string? externalWorkbookLinkReason)) {
                reason = externalWorkbookLinkReason ?? "external workbook links";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.Connections)
                || HasRelatedPart(workbookPart, "connections")) {
                reason = "connections or query tables";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.SlicerCache)
                || HasPart(workbookPart, ExcelPartKind.TimelineCache)
                || HasRelatedPart(workbookPart, "slicer")
                || HasRelatedPart(workbookPart, "timeline")) {
                reason = "slicers or timelines";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.CellMetadata)
                || HasPartWithRelationship(workbookPart, CustomDataPropertiesRelationship)
                || HasPart(workbookPart, ExcelPartKind.CustomXmlMappings)
                || HasPartWithRelationship(workbookPart, FeaturePropertyBagsRelationship)) {
                reason = "workbook metadata extensions";
                return false;
            }

            if (HasPartWithRelationship(workbookPart, RichDataArrayRelationship)
                || HasPart(workbookPart, ExcelPartKind.RichValues)
                || HasPart(workbookPart, ExcelPartKind.RichValueStructures)
                || HasPartWithRelationship(workbookPart, RichValueTypesRelationship)
                || HasPartWithRelationship(workbookPart, RichValueWebImageRelationship)
                || HasPartWithRelationship(workbookPart, SupportingPropertyBagRelationship)
                || HasPartWithRelationship(workbookPart, SupportingPropertyBagStructureRelationship)) {
                reason = "rich data features";
                return false;
            }

            if (HasPartWithRelationship(workbookPart, RichStylesRelationship)) {
                reason = "rich styles";
                return false;
            }

            if (HasPartWithRelationship(workbookPart, VolatileDependenciesRelationship)) {
                reason = "volatile dependency metadata";
                return false;
            }

            if (HasPart(workbookPart, ExcelPartKind.WorkbookRevisionHeader)
                || HasPartWithRelationship(workbookPart, UserNamesRelationship)) {
                reason = "revision or user data";
                return false;
            }

            if (HasPartWithRelationship(workbookPart, AttachedToolbarsRelationship)) {
                reason = "attached toolbars";
                return false;
            }

            return true;
        }

        private static bool SupportsWorkbookSingletonElements(OfficeXmlNode workbook, out string? reason) {
            reason = null;
            return SupportsSingleWorkbookElement(workbook, "workbookPr", "workbook property elements", out reason)
                && SupportsSingleWorkbookElement(workbook, "fileSharing", "write-reservation elements", out reason)
                && SupportsSingleWorkbookElement(workbook, "workbookProtection", "workbook protection elements", out reason)
                && SupportsSingleWorkbookElement(workbook, "bookViews", "book-view containers", out reason)
                && SupportsSingleWorkbookElement(workbook, "sheets", "sheet collections", out reason)
                && SupportsSingleWorkbookElement(workbook, "externalReferences", "external-reference collections", out reason)
                && SupportsSingleWorkbookElement(workbook, "definedNames", "defined-name collections", out reason)
                && SupportsSingleWorkbookElement(workbook, "calcPr", "calculation property elements", out reason)
                && SupportsSingleWorkbookElement(workbook, "pivotCaches", "PivotCache collections", out reason)
                && SupportsSingleWorkbookElement(workbook, "customWorkbookViews", "custom workbook-view containers", out reason)
                && SupportsSingleWorkbookElement(workbook, "extLst", "workbook extension-list elements", out reason);
        }

        private static bool SupportsSingleWorkbookElement(OfficeXmlNode workbook, string localName, string featureName, out string? reason) {
            reason = null;
            if (workbook.Children(Main, localName).Count > 1) {
                reason = $"multiple workbook {featureName}";
                return false;
            }

            return true;
        }

        private static bool SupportsCustomWorkbookViews(OfficeXmlNode workbook, out string? reason) {
            reason = null;
            if (workbook.Child(Main, "customWorkbookViews").Child(Main, "customWorkbookView").Exists) {
                reason = "custom workbook views";
                return false;
            }

            return true;
        }

        private static bool SupportsWorkbookProtection(OfficeXmlNode workbook, out string? reason) {
            reason = null;
            OfficeXmlNode protection = workbook.Child(Main, "workbookProtection");
            if (protection.IsNone) {
                return true;
            }

            if (HasAnyAttribute(
                protection,
                "workbookAlgorithmName",
                "workbookHashValue",
                "workbookSaltValue",
                "workbookSpinCount")) {
                reason = "modern workbook protection hashes";
                return false;
            }

            if (!IsSupportedLegacyHash(protection.Attribute("workbookPassword"))) {
                reason = "invalid workbook protection password hashes";
                return false;
            }

            if (HasAnyAttribute(
                    protection,
                    "revisionsAlgorithmName",
                    "revisionsHashValue",
                    "revisionsSaltValue",
                    "revisionsSpinCount")) {
                reason = "workbook revision protection";
                return false;
            }

            if (!IsSupportedLegacyHash(protection.Attribute("revisionsPassword"))) {
                reason = "invalid workbook revision protection password hashes";
                return false;
            }

            return true;
        }

        private static bool SupportsWriteReservation(OfficeXmlNode workbook, out string? reason) {
            reason = null;
            OfficeXmlNode fileSharing = workbook.Child(Main, "fileSharing");
            if (fileSharing.IsNone) {
                return true;
            }

            string? userName = fileSharing.Attribute("userName");
            if (userName != null && userName.Length > 54) {
                reason = "write-reservation user names longer than 54 characters";
                return false;
            }

            if (!IsSupportedLegacyHash(GetFileSharingReservationPassword(fileSharing))) {
                reason = "invalid write-reservation password hashes";
                return false;
            }

            return true;
        }

        internal static bool SupportsWorkbookCalculationProperties(OfficeXmlNode workbook, out string? reason) {
            reason = null;
            OfficeXmlNode properties = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "calcPr");
            if (properties.IsNone) {
                return true;
            }
            if (properties.FirstChild.Exists) {
                reason = "workbook calculation properties";
                return false;
            }

            foreach (OfficeXmlAttribute attribute in properties.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                    || !IsSupportedWorkbookCalculationAttribute(attribute)) {
                    reason = "workbook calculation properties";
                    return false;
                }
            }

            return true;
        }

        private static bool IsSupportedWorkbookCalculationAttribute(OfficeXmlAttribute attribute) =>
            attribute.LocalName switch {
                "fullCalcOnLoad" or "forceFullCalc" or "fullPrecision" or "iterate" or "calcOnSave" =>
                    OfficeXmlViewValues.ParseBoolean(attribute.Value).HasValue,
                "calcMode" => attribute.Value is "auto" or "autoNoTable" or "manual",
                "refMode" => attribute.Value is "A1" or "R1C1",
                "iterateCount" => OfficeXmlViewValues.ParseUInt32(attribute.Value).HasValue,
                "iterateDelta" => OfficeXmlViewValues.ParseDouble(attribute.Value).HasValue,
                _ => false
            };

        private static bool SupportsWorksheetPrinterSettings(ExcelPartRef worksheetPart, out string? reason) {
            reason = null;
            ExcelPartRef[] printerSettingsParts = PartsWithRelationship(worksheetPart, PrinterSettingsRelationship).ToArray();
            if (printerSettingsParts.Length > 1) {
                reason = "multiple worksheet printer settings parts";
                return false;
            }

            foreach (ExcelPartRef printerSettingsPart in printerSettingsParts) {
                using Stream stream = printerSettingsPart.OpenRead();
                if (stream.Length > ushort.MaxValue - 2L) {
                    reason = "printer settings payload lengths outside BIFF8 limits";
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsWorksheetManualPageBreaks(ExcelSheet sheet, out string? reason) {
            reason = null;
            IReadOnlyList<int> rowPageBreaks = sheet.GetManualRowPageBreaks();
            if (rowPageBreaks.Count > 1026) {
                reason = "manual row page break counts outside BIFF8 limits";
                return false;
            }

            if (rowPageBreaks.Any(row => row <= 0 || row > ushort.MaxValue)) {
                reason = "manual row page breaks outside BIFF8 worksheet limits";
                return false;
            }

            IReadOnlyList<int> columnPageBreaks = sheet.GetManualColumnPageBreaks();
            if (columnPageBreaks.Count > 255) {
                reason = "manual column page break counts outside BIFF8 limits";
                return false;
            }

            if (columnPageBreaks.Any(column => column <= 0 || column >= 256)) {
                reason = "manual column page breaks outside BIFF8 worksheet limits";
                return false;
            }

            return true;
        }

        private static bool SupportsWorksheetPackageParts(ExcelPartRef worksheetPart, out string? reason) {
            reason = null;
            OfficeXmlNode worksheet = worksheetPart.Root;
            if (HasPart(worksheetPart, ExcelPartKind.Pivot)) {
                reason = "PivotTables";
                return false;
            }

            if (worksheetPart.HasDataPartReferences) {
                reason = "data part relationships";
                return false;
            }

            if (!HasPart(worksheetPart, ExcelPartKind.WorksheetComments)
                && (HasPart(worksheetPart, ExcelPartKind.VmlDrawing) || HasRelatedPart(worksheetPart, "vmlDrawing"))) {
                reason = "legacy VML drawings or shapes";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.QueryTable)
                || HasRelatedPart(worksheetPart, "queryTable")) {
                reason = "connections or query tables";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.EmbeddedPackage)
                || HasPart(worksheetPart, ExcelPartKind.EmbeddedObject)
                || HasChildWithChildren(worksheet, "oleObjects", "oleObject")) {
                reason = "embedded OLE objects or packages";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.ControlProperties)
                || HasPartWithRelationship(worksheetPart, ControlRelationship)
                || HasPartWithRelationship(worksheetPart, ControlBinaryRelationship)
                || worksheet.Child(Main, "controls").Exists) {
                reason = "form controls";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.Slicers)
                || HasPart(worksheetPart, ExcelPartKind.Timeline)
                || HasRelatedPart(worksheetPart, "slicer")
                || HasRelatedPart(worksheetPart, "timeline")) {
                reason = "slicers or timelines";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.Image)
                || HasPartWithRelationship(worksheetPart, Model3DRelationship)) {
                reason = "drawings, images, or charts";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.SingleCellTable)) {
                reason = "tables";
                return false;
            }

            if (HasPart(worksheetPart, ExcelPartKind.NamedSheetViews)) {
                reason = "named sheet views";
                return false;
            }

            if (HasPartWithRelationship(worksheetPart, SortMapRelationship)) {
                reason = "worksheet sort maps";
                return false;
            }

            if (HasPartWithRelationship(worksheetPart, CustomPropertyRelationship)) {
                reason = "worksheet custom properties";
                return false;
            }

            return true;
        }

        private static bool HasPart(ExcelPartRef container, ExcelPartKind kind) => container.FirstPartOfKind(kind).Exists;

        // Parts known by their relationship type that ExcelPartKind does not name.
        private const string CustomDataPropertiesRelationship = "http://schemas.microsoft.com/office/2007/relationships/customDataProps";
        private const string FeaturePropertyBagsRelationship = "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag";
        private const string RichDataArrayRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdArray";
        private const string RichValueTypesRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";
        private const string RichValueWebImageRelationship = "http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage";
        private const string SupportingPropertyBagRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdSupportingPropertyBag";
        private const string SupportingPropertyBagStructureRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdSupportingPropertyBagStructure";
        private const string RichStylesRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/richStyles";
        private const string VolatileDependenciesRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/volatileDependencies";
        private const string UserNamesRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/usernames";
        private const string AttachedToolbarsRelationship = "http://schemas.microsoft.com/office/2006/relationships/attachedToolbars";
        private const string PrinterSettingsRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings";
        private const string ControlRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/control";
        private const string ControlBinaryRelationship = "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary";
        private const string Model3DRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/model3d";
        private const string SortMapRelationship = "http://schemas.microsoft.com/office/2006/relationships/wsSortMap";
        private const string CustomPropertyRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty";

        private static IEnumerable<ExcelPartRef> PartsWithRelationship(ExcelPartRef container, string relationshipType) {
            foreach ((_, ExcelPartRef part) in container.Parts) {
                if (string.Equals(part.NormalizedRelationshipType, relationshipType, StringComparison.Ordinal)) yield return part;
            }
        }

        private static bool HasPartWithRelationship(ExcelPartRef container, string relationshipType) =>
            PartsWithRelationship(container, relationshipType).Any();

        private static bool HasRelatedPart(ExcelPartRef container, string relationshipTypeFragment) {
            return container.Parts.Any(pair =>
                (pair.Part.RelationshipType ?? string.Empty).IndexOf(relationshipTypeFragment, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        /// <summary>The Office 2010 data validation extension is written as ordinary validation records.</summary>
        private static bool HasWorksheetExtensionsOtherThanDataValidations(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode list in worksheet.Children(Main, "extLst")) {
                foreach (OfficeXmlNode extension in list.Children(Main, "ext")) {
                    if (!ExcelSheet.IsDataValidationOnlyExtension(extension)) return true;
                }
            }
            return false;
        }

        private static bool HasChildWithChildren(OfficeXmlNode parent, string localName, string childLocalName) {
            foreach (OfficeXmlNode child in parent.Children(Main, localName)) {
                if (child.Child(Main, childLocalName).Exists) return true;
            }

            return false;
        }

        private static bool IsSupportedSheetProtection(OfficeXmlNode protection, out string? reason) {
            reason = null;
            if (protection.BooleanAttribute("sheet") == false) {
                reason = "worksheet protection permission exceptions";
                return false;
            }

            if (HasAnyAttribute(protection, "algorithmName", "hashValue", "saltValue", "spinCount")) {
                reason = "modern worksheet protection hashes";
                return false;
            }

            if (!IsSupportedLegacyHash(protection.Attribute("password"))) {
                reason = "invalid worksheet protection password hashes";
                return false;
            }

            return true;
        }

        private static bool SupportsWorksheetMetadataElements(OfficeXmlNode worksheet, out string? reason) {
            reason = null;
            if (HasChildWithChildren(worksheet, "customSheetViews", "customSheetView")) {
                reason = "custom sheet views";
                return false;
            }

            foreach (OfficeXmlNode properties in worksheet.Children(Main, "sheetCalcPr")) {
                if (!SupportsWorksheetCalculationProperties(properties)) {
                    reason = "worksheet calculation properties";
                    return false;
                }
            }

            foreach (OfficeXmlNode properties in worksheet.Children(Main, "phoneticPr")) {
                if (!LegacyXlsWriter.SupportsWorksheetPhoneticProperties(properties, out reason)) {
                    reason ??= "worksheet phonetic settings";
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsWorksheetSingletonElements(OfficeXmlNode worksheet, out string? reason) {
            reason = null;
            return SupportsSingleWorksheetElement(worksheet, "sheetPr", "property elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "dimension", "dimension elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "sheetViews", "view containers", out reason)
                && SupportsSingleWorksheetElement(worksheet, "sheetFormatPr", "format property elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "cols", "column collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "sheetData", "sheet data elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "mergeCells", "merged-cell collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "autoFilter", "AutoFilter", out reason)
                && SupportsSingleWorksheetElement(worksheet, "dataValidations", "data-validation collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "sortState", "sort-state elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "hyperlinks", "hyperlink collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "printOptions", "print-option elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "pageMargins", "page-margin elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "pageSetup", "page-setup elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "headerFooter", "header/footer elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "rowBreaks", "row-break collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "colBreaks", "column-break collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "sheetProtection", "worksheet protection elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "protectedRanges", "protected-range collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "ignoredErrors", "ignored-error collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "cellWatches", "cell-watch collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "scenarios", "scenario collections", out reason)
                && SupportsSingleWorksheetElement(worksheet, "dataConsolidate", "data-consolidation elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "sheetCalcPr", "worksheet calculation property elements", out reason)
                && SupportsSingleWorksheetElement(worksheet, "phoneticPr", "worksheet phonetic setting elements", out reason);
        }

        private static bool SupportsSingleWorksheetElement(OfficeXmlNode worksheet, string localName, string featureName, out string? reason) {
            reason = null;
            if (worksheet.Children(Main, localName).Count > 1) {
                reason = $"multiple worksheet {featureName}";
                return false;
            }

            return true;
        }

        private static bool HasSparklineMetadata(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode descendant in ExcelWorksheetMarkupScan.SelfAndDescendants(worksheet)) {
                if (string.Equals(descendant.LocalName, "sparklineGroups", StringComparison.Ordinal)
                    || string.Equals(descendant.LocalName, "sparkline", StringComparison.Ordinal)) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsSupportedLegacyHash(string? value) {
            return string.IsNullOrWhiteSpace(value)
                || ushort.TryParse(value!.Trim(), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _);
        }

        private static string? GetFileSharingReservationPassword(OfficeXmlNode fileSharing) {
            foreach (OfficeXmlAttribute attribute in fileSharing.Attributes()) {
                if (string.Equals(attribute.LocalName, "reservationPassword", StringComparison.Ordinal)) {
                    return string.IsNullOrWhiteSpace(attribute.Value) ? null : attribute.Value;
                }
            }

            return null;
        }

        private static bool SupportsHeaderFooterText(ExcelSheet.ExcelHeaderFooterInfo headerFooter, out string? reason) {
            reason = null;
            string? oddHeaderText = BuildHeaderFooterText(headerFooter.HeaderLeft, headerFooter.HeaderCenter, headerFooter.HeaderRight);
            string? oddFooterText = BuildHeaderFooterText(headerFooter.FooterLeft, headerFooter.FooterCenter, headerFooter.FooterRight);
            if (!SupportsBiffUnicodeStringRecord(oddHeaderText) || !SupportsBiffUnicodeStringRecord(oddFooterText)) {
                reason = "header or footer text lengths outside BIFF8 limits";
                return false;
            }

            string? firstHeaderText = BuildHeaderFooterText(headerFooter.FirstHeaderLeft, headerFooter.FirstHeaderCenter, headerFooter.FirstHeaderRight);
            string? firstFooterText = BuildHeaderFooterText(headerFooter.FirstFooterLeft, headerFooter.FirstFooterCenter, headerFooter.FirstFooterRight);
            string? evenHeaderText = BuildHeaderFooterText(headerFooter.EvenHeaderLeft, headerFooter.EvenHeaderCenter, headerFooter.EvenHeaderRight);
            string? evenFooterText = BuildHeaderFooterText(headerFooter.EvenFooterLeft, headerFooter.EvenFooterCenter, headerFooter.EvenFooterRight);

            if (!SupportsHeaderFooterExtensionRecord(firstHeaderText, firstFooterText, evenHeaderText, evenFooterText)) {
                reason = "header or footer text lengths outside BIFF8 limits";
                return false;
            }

            return true;
        }

        private static bool SupportsBiffUnicodeStringRecord(string? value) {
            if (string.IsNullOrEmpty(value)) {
                return true;
            }

            string text = value!;
            return text.Length <= ushort.MaxValue
                && 3L + GetEncodedHeaderFooterByteCount(text) <= ushort.MaxValue;
        }

        private static bool SupportsHeaderFooterExtensionRecord(params string?[] values) {
            long payloadLength = 38L;
            foreach (string? value in values) {
                if (string.IsNullOrEmpty(value)) {
                    continue;
                }

                string text = value!;
                if (text.Length > ushort.MaxValue) {
                    return false;
                }

                payloadLength += 1L + GetEncodedHeaderFooterByteCount(text);
                if (payloadLength > ushort.MaxValue) {
                    return false;
                }
            }

            return true;
        }

        private static string? BuildHeaderFooterText(string? left, string? center, string? right) {
            var builder = new StringBuilder();
            if (!string.IsNullOrEmpty(left)) {
                builder.Append("&L").Append(EscapeHeaderFooterText(left!));
            }

            if (!string.IsNullOrEmpty(center)) {
                builder.Append("&C").Append(EscapeHeaderFooterText(center!));
            }

            if (!string.IsNullOrEmpty(right)) {
                builder.Append("&R").Append(EscapeHeaderFooterText(right!));
            }

            return builder.Length == 0 ? null : builder.ToString();
        }

        private static string EscapeHeaderFooterText(string text) {
            var builder = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++) {
                char ch = text[i];
                if (ch == '&' && (i + 1 >= text.Length || !IsHeaderFooterTokenStarter(text[i + 1]))) {
                    builder.Append("&&");
                } else {
                    builder.Append(ch);
                }
            }

            return builder.ToString();
        }

        private static bool IsHeaderFooterTokenStarter(char ch) {
            return char.IsDigit(ch)
                || ch == '&'
                || ch == 'A'
                || ch == 'B'
                || ch == 'D'
                || ch == 'E'
                || ch == 'F'
                || ch == 'G'
                || ch == 'I'
                || ch == 'K'
                || ch == 'L'
                || ch == 'N'
                || ch == 'P'
                || ch == 'R'
                || ch == 'S'
                || ch == 'T'
                || ch == 'U'
                || ch == 'X'
                || ch == 'Y'
                || ch == 'Z';
        }

        private static long GetEncodedHeaderFooterByteCount(string value) {
            for (int i = 0; i < value.Length; i++) {
                if (value[i] > 0x7f) {
                    return (long)value.Length * 2L;
                }
            }

            return value.Length;
        }

        internal static bool SupportsWorksheetCalculationProperties(OfficeXmlNode properties) {
            if (properties.FirstChild.Exists) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in properties.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                    || !string.Equals(attribute.LocalName, "fullCalcOnLoad", StringComparison.Ordinal)
                    || !OfficeXmlViewValues.ParseBoolean(attribute.Value).HasValue) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsWorksheetPanes(OfficeXmlNode worksheet, out string? reason) {
            reason = null;
            foreach (OfficeXmlNode sheetView in worksheet.Child(Main, "sheetViews").Children(Main, "sheetView")) {
                OfficeXmlNode pane = sheetView.Child(Main, "pane");
                if (pane.IsNone) {
                    continue;
                }

                string? state = pane.Attribute("state");
                if (state is "frozen" or "frozenSplit") {
                    continue;
                }

                if (state != null || HasSplit(pane.DoubleAttribute("xSplit")) || HasSplit(pane.DoubleAttribute("ySplit"))) {
                    if (state != null && state != "split") {
                        reason = "worksheet panes";
                        return false;
                    }

                    if (!IsSupportedSplitPane(pane, out reason)) {
                        return false;
                    }
                }
            }

            return true;
        }

        private static bool IsSupportedSplitPane(OfficeXmlNode pane, out string? reason) {
            reason = null;
            if (!IsSupportedSplitCoordinate(pane.DoubleAttribute("xSplit")) || !IsSupportedSplitCoordinate(pane.DoubleAttribute("ySplit"))) {
                reason = "split pane coordinates";
                return false;
            }

            string? topLeftCell = pane.Attribute("topLeftCell");
            if (topLeftCell != null
                && (!ExcelA1.TryParseCellReferenceFast(topLeftCell, out int row, out int column)
                    || row < 1
                    || row > 65536
                    || column < 1
                    || column > 256)) {
                reason = "split pane top-left cells";
                return false;
            }

            string? activePane = pane.Attribute("activePane");
            if (activePane != null && activePane is not ("bottomRight" or "topRight" or "bottomLeft" or "topLeft")) {
                reason = "split pane active panes";
                return false;
            }

            return true;
        }

        private static bool IsSupportedSplitCoordinate(double? value) {
            if (!value.HasValue || Math.Abs(value.Value) <= double.Epsilon) {
                return true;
            }

            return !double.IsNaN(value.Value)
                && !double.IsInfinity(value.Value)
                && value.Value >= 0D
                && value.Value <= ushort.MaxValue
                && Math.Abs(value.Value - Math.Round(value.Value)) <= double.Epsilon;
        }

        private static bool SupportsWorksheetViewModes(OfficeXmlNode worksheet, out string? reason) {
            reason = null;
            List<OfficeXmlNode> sheetViews = GetWorksheetSheetViews(worksheet);
            foreach (OfficeXmlNode sheetView in sheetViews) {
                string? view = sheetView.Attribute("view");
                if (view is null or "normal" or "pageBreakPreview" or "pageLayout") {
                    continue;
                }

                reason = $"worksheet view mode '{view}'";
                return false;
            }

            if (sheetViews.Count > 1) {
                for (int i = 0; i < sheetViews.Count; i++) {
                    OfficeXmlNode sheetView = sheetViews[i];
                    if (sheetView.Attribute("view") == "pageLayout") {
                        reason = "multiple worksheet views with page layout mode";
                        return false;
                    }

                    if (sheetView.Child(Main, "pane").Exists) {
                        reason = "multiple worksheet views with pane metadata";
                        return false;
                    }

                }
            }

            return true;
        }

        private static List<OfficeXmlNode> GetWorksheetSheetViews(OfficeXmlNode worksheet) {
            var sheetViews = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode container in worksheet.Children(Main, "sheetViews")) {
                foreach (OfficeXmlNode sheetView in container.Children(Main, "sheetView")) sheetViews.Add(sheetView);
            }

            return sheetViews;
        }

        private static bool HasAnyAttribute(OfficeXmlNode element, params string[] localNames) {
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                foreach (string localName in localNames) {
                    if (string.Equals(attribute.LocalName, localName, StringComparison.Ordinal)) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool HasSplit(double? split) {
            return split.HasValue && Math.Abs(split.Value) > double.Epsilon;
        }
    }
}

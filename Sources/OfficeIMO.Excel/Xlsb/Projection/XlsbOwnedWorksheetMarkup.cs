using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects worksheet metadata into an owned SpreadsheetML part around its streamed grid.</summary>
    internal static class XlsbOwnedWorksheetMarkup {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int Relationships = OfficeXmlNamespaces.Relationships;
        private const string HyperlinkRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "hyperlink";

        internal static OfficeXmlNode Create(OfficeOpcEditablePackage package, string partName, XlsbSheet source,
            bool tabSelected, XlsbOwnedRelatedParts related) {
            var tree = OfficeXmlTree.Create(package.Namespaces, Spreadsheet, "worksheet");
            var worksheet = new OfficeXmlNode(tree, tree.Root);
            if (source.Properties != null) XlsbWorksheetPropertiesProjector.Apply(worksheet, source.Properties);
            XlsbWorksheetGeometryMarkup.WriteBeforeGrid(worksheet, source, tabSelected);
            XlsbWorksheetMarkup.Append(worksheet, "sheetData");
            if (source.Protection != null) XlsbWorksheetProtectionProjector.Apply(worksheet, source.Protection);
            WriteFeatures(worksheet, source, XlsbProtectedRangeCodec.ElementName);
            if (source.AutoFilter != null) XlsbWorksheetAutoFilterProjector.Append(worksheet, source.AutoFilter);
            WriteFeatures(worksheet, source, "sortState");
            XlsbWorksheetGeometryMarkup.WriteMerges(worksheet, source.MergedRanges);

            WriteFeatures(worksheet, source, "phoneticPr", "conditionalFormatting", "dataValidations");
            XlsbWorksheetHyperlinkProjector.Append(worksheet, source.Hyperlinks,
                (target, id) => package.AddRelationship(partName, HyperlinkRelationship,
                    target.OriginalString, external: true, id: id));
            XlsbWorksheetPrintSettingsProjector.Apply(worksheet, source.PrintOptions, source.PageMargins, source.PageSetup, source.HeaderFooter);
            if (source.PrinterSettingsPartName != null) {
                related.Link(partName, source.PrinterSettingsPartName, Write.XlsbWorksheetPrinterSettings.RelationshipType,
                    source.PageSetup!.PrinterSettingsRelationshipId);
            }
            WriteFeatures(worksheet, source, "rowBreaks", "colBreaks", "ignoredErrors");
            if (source.DrawingRelationshipId is string id && source.DrawingPartName is string drawing) {
                related.Link(partName, drawing, source.Relationships[id].Type, id);
                XlsbWorksheetMarkup.Append(worksheet, "drawing").SetAttribute(Relationships, "id", id);
            }
            return worksheet;
        }

        /// <summary>Adds the header and footer pictures, which follow the comment drawing in a worksheet.</summary>
        internal static void WriteHeaderPictures(OfficeXmlNode worksheet, XlsbSheet source, string partName, XlsbOwnedRelatedParts related) {
            if (source.HeaderPicturesPartName == null) return;
            related.Link(partName, source.HeaderPicturesPartName, Read.XlsbCommentRelationships.VmlDrawing, source.HeaderPicturesRelationshipId!);
            WriteFeatures(worksheet, source, Write.XlsbWorksheetHeaderPictures.ElementName);
        }

        internal static void WriteChartSheet(OfficeXmlNode chartsheet, XlsbSheet source, bool tabSelected,
            string partName, XlsbOwnedRelatedParts related) {
            string drawingId = source.DrawingRelationshipId!;
            XlsbPackageRelationship drawing = source.Relationships[drawingId];
            related.Link(partName, XlsbPackagePartReader.ResolveTarget(source.PartName!, drawing.Target), drawing.Type, drawingId);
            WriteChartSheetMarkup(chartsheet, source.ChartCodeName, tabSelected, drawingId);
        }

        internal static void WriteChartSheetMarkup(OfficeXmlNode chartsheet, string? codeName, bool tabSelected, string drawingId) {
            if (!string.IsNullOrEmpty(codeName))
                XlsbWorksheetMarkup.Append(chartsheet, "sheetPr").SetAttribute("codeName", codeName);
            OfficeXmlNode view = XlsbWorksheetMarkup.Append(XlsbWorksheetMarkup.Append(chartsheet, "sheetViews"), "sheetView");
            view.SetUInt32Attribute("workbookViewId", 0U);
            if (tabSelected) view.SetBooleanAttribute("tabSelected", true);
            XlsbWorksheetMarkup.Append(chartsheet, "drawing").SetAttribute(Relationships, "id", drawingId);
        }

        // Binary feature readers already supply their SpreadsheetML fragments. Match only recognised direct children
        // and group them in worksheet schema order, as the model's worksheet save does.
        internal static void WriteFeatures(OfficeXmlNode worksheet, XlsbSheet source, params string[] localNames) {
            foreach (string name in localNames) {
                foreach (OfficeXmlNode element in source.FeatureElements) {
                    if (element.Is(Spreadsheet, name)) worksheet.Append(element);
                }
            }
        }
    }
}

using OfficeIMO.Excel.Xlsb.Biff12;
using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Builds the editable projection of a BIFF12 workbook directly as an OfficeIMO Open XML package.</summary>
    internal static class XlsbOwnedWorkbookProjector {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int Relationships = OfficeXmlNamespaces.Relationships;
        private const string RelationshipPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
        private const string WorkbookPart = "/xl/workbook.xml";
        private const string StylesPart = "/xl/styles.xml";
        private const string ThemePart = "/xl/theme/theme1.xml";
        private const string WorksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
        private const string ChartsheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";

        internal static bool CanWrite(XlsbWorkbook workbook) => workbook.Sheets.Count != 0;

        internal static byte[]? Write(OfficeOpcEditablePackage package, XlsbWorkbook native,
            Func<string, ISet<string>, string> worksheetName, Action<string, string?, bool> recordMutation,
            CancellationToken cancellationToken) {
            OfficeXmlTree workbookTree = package.GetXml(WorkbookPart);
            var workbook = new OfficeXmlNode(workbookTree, workbookTree.Root);
            string[] relativeSheetParts = NameSheetParts(native.Sheets);
            var related = new XlsbOwnedRelatedParts(package, native, relativeSheetParts, cancellationToken);
            if (native.Stylesheet != null) {
                OfficeXmlTree styles = package.GetXml(StylesPart);
                var root = new OfficeXmlNode(styles, styles.Root);
                for (OfficeXmlNode child = root.FirstChild; child.Exists; child = root.FirstChild) child.Remove();
                XlsbStylesheetMarkup.Write(root, native.Stylesheet);
            }
            if (native.HasMultilineText && !TryRetainAutomaticWrapFormat(package)) return null;

            XlsbWriteReservation.Apply(workbook, native.WriteReservation);
            XlsbWorkbookProperties.Apply(workbook, native);
            XlsbCompatibilityVersionCodec.Apply(workbook, native);
            if (native.WorkbookProtection != null) XlsbWorkbookProtectionProjector.Apply(workbook, native.WorkbookProtection);

            int originalActive = (int)Math.Min(native.ActiveTab ?? 0U, (uint)(native.Sheets.Count - 1));
            int firstSheet = (int)Math.Min(native.FirstSheet ?? 0U, (uint)(native.Sheets.Count - 1));
            int active = ChooseVisibleTab(native.Sheets, originalActive);
            if (active != originalActive && firstSheet > active) firstSheet = active;
            bool ownWindow = native.Window?.HasSettings == true;
            if (active != 0 || originalActive != 0 || firstSheet != 0 || ownWindow) {
                OfficeXmlNode view = XlsbWorksheetMarkup.Append(XlsbWorkbookMarkup.Add(workbook, "bookViews"), "workbookView");
                native.Window?.Apply(view);
                if (active != 0 || originalActive != 0 || firstSheet != 0) view.SetUInt32Attribute("activeTab", (uint)active);
                if (firstSheet != 0) view.SetUInt32Attribute("firstSheet", (uint)firstSheet);
            }
            OfficeXmlNode sheets = XlsbWorkbookMarkup.Add(workbook, "sheets");
            WriteExternalLinks(package, workbook, native);

            ExcelDeferredSharedStrings strings = ExcelDeferredSharedStrings.Load(package, partName: null)!;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, string> pivotCaches = WritePivotCaches(package, workbook, native);
            int tabIndex = 0, pivotIndex = 0, tableIndex = 0, commentsIndex = 0;
            foreach (XlsbSheet source in native.Sheets) {
                cancellationToken.ThrowIfCancellationRequested();
                string name = source.IsChartSheet ? source.Name : worksheetName(source.Name, names);
                names.Add(name);
                bool selected = active != originalActive && tabIndex == active
                    || (active == originalActive || tabIndex != originalActive) && source.TabSelected == true;
                string relativeName = relativeSheetParts[tabIndex];
                string relationshipType;
                if (source.IsChartSheet) {
                    relationshipType = RelationshipPrefix + "chartsheet";
                    string nameInPackage = "/xl/" + relativeName;
                    OfficeXmlTree tree = package.CreateXmlPart(nameInPackage, ChartsheetContentType, Spreadsheet, "chartsheet");
                    XlsbOwnedWorksheetMarkup.WriteChartSheet(new OfficeXmlNode(tree, tree.Root), source, selected, nameInPackage, related);
                } else {
                    relationshipType = RelationshipPrefix + "worksheet";
                    string nameInPackage = "/xl/" + relativeName;
                    OfficeXmlNode layout = XlsbOwnedWorksheetMarkup.Create(package, nameInPackage, source, selected, related);
                    if (source.Comments != null) {
                        XlsbWorksheetCommentProjector.Apply(package, nameInPackage, layout, source.Comments,
                            native.Stylesheet, related, ++commentsIndex);
                    }
                    foreach ((string id, string partName) in source.ThreadedCommentParts)
                        related.Link(nameInPackage, partName, OfficeIMO.Excel.Xlsb.Write.XlsbThreadedCommentParts.CommentRelationshipType, id);
                    WritePivotTables(package, nameInPackage, source, native, pivotCaches, ref pivotIndex);
                    XlsbOwnedWorksheetMarkup.WriteHeaderPictures(layout, source, nameInPackage, related);
                    XlsbWorksheetTableProjector.Apply(package, nameInPackage, layout, source, ref tableIndex);
                    XlsbOwnedWorksheetMarkup.WriteFeatures(layout, source, "extLst");
                    WriteFilterControls(package, nameInPackage, layout, source.FilterControls, native, () => XlsbWorksheetMarkup.Append(layout, "extLst"));
                    foreach (XlsbCell cell in source.Cells) {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (cell.Kind == XlsbCellValueKind.Text && cell.Value is string { Length: > 0 } text
                            && strings.TryGetOrAdd(text, ExcelSheet.CellValuePlainStringPromotionSharedStringCount, out _)) {
                            strings.AddedReferences++;
                        }
                    }
                    package.CreateStreamedPart(nameInPackage, WorksheetContentType, stream =>
                        XlsbWorksheetGridProjector.WriteWorksheet(stream, source, LookupSharedString,
                            (reference, retainsCache) => recordMutation(nameInPackage, reference, retainsCache),
                            cancellationToken, layout, native.Stylesheet));
                }
                OfficeXmlNode sheet = XlsbWorksheetMarkup.Append(sheets, "sheet");
                sheet.SetAttribute("name", name);
                sheet.SetUInt32Attribute("sheetId", checked((uint)++tabIndex));
                sheet.SetAttribute(Relationships, "id", package.AddRelationship(WorkbookPart, relationshipType, relativeName));
                if (source.State == 1) sheet.SetAttribute("state", "hidden");
                else if (source.State == 2) sheet.SetAttribute("state", "veryHidden");
            }

            WriteFilterControls(package, WorkbookPart, workbook, native.FilterControls, native, () => XlsbWorkbookMarkup.Add(workbook, "extLst"));
            XlsbDefinedNameProjector.Apply(workbook, native.DefinedNames);
            if (native.CalculationProperties != null) XlsbCalculationPropertiesProjector.Apply(workbook, native.CalculationProperties);
            if (native.ThemePartName != null) related.ReplaceTheme(WorkbookPart, ThemePart, native.ThemePartName);
            if (native.VbaProjectPartName != null)
                related.Link(WorkbookPart, native.VbaProjectPartName, "http://schemas.microsoft.com/office/2006/relationships/vbaProject");
            foreach (string partName in native.CustomXmlParts)
                related.Link(WorkbookPart, partName, OfficeIMO.Excel.Xlsb.Write.XlsbWorkbookRelatedPartWriter.CustomXmlRelationshipType);
            foreach ((_, string partName) in native.PersonParts)
                related.Link(WorkbookPart, partName, OfficeIMO.Excel.Xlsb.Write.XlsbThreadedCommentParts.PersonRelationshipType);
            if (native.CarriedRichValues != null) {
                foreach ((_, string type, string partName) in native.RichValueParts) related.Link(WorkbookPart, partName, type);
            }
            if (native.HasDynamicArrays || native.RichErrors.Count != 0 || native.CarriedRichValues?.Count > 0) {
                byte[] metadata = ExcelSheet.CreateCellMetadata(native.HasDynamicArrays, native.RichErrors, native.CarriedRichValues, out byte[]? richValues, out byte[]? richStructures);
                if (richValues != null) AddRichPart(ExcelPartKind.RichValues, richValues);
                if (richStructures != null) AddRichPart(ExcelPartKind.RichValueStructures, richStructures);
                package.CreateBinaryPart("/xl/metadata.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml", metadata);
                package.AddRelationship(WorkbookPart, Biff12.XlsbCellMetadata.RelationshipType, "metadata.xml");
            }
            if (!strings.TryWrite(package, WorkbookPart, declareNewCounts: false)) throw new InvalidOperationException("The projected workbook cannot add its shared strings.");

            XlsbDocumentPropertiesProjector.Apply(package, native);
            ExcelDocument.CreateApplicationPropertiesIfMissing(package, related: package.PartExists("/docProps/app.xml"));
            using var output = new MemoryStream(16 * 1024);
            package.Save(output);
            return output.ToArray();

            void AddRichPart(ExcelPartKind kind, byte[] content) {
                ExcelPackagePartType type = ExcelPackagePartTypes.Get(kind);
                string name = "richData/" + type.Name + ".xml";
                package.CreateBinaryPart("/xl/" + name, type.ContentType, content);
                package.AddRelationship(WorkbookPart, type.RelationshipType, name);
            }

            int? LookupSharedString(string text) {
                int index = strings.IndexOf(text);
                return index < 0 ? null : index;
            }
        }

        private static void WriteExternalLinks(OfficeOpcEditablePackage package, OfficeXmlNode workbook, XlsbWorkbook native) {
            if (native.ExternalLinks.Count == 0) return;
            OfficeXmlNode references = XlsbWorkbookMarkup.Add(workbook, "externalReferences");
            foreach (XlsbExternalLink link in native.ExternalLinks) {
                string relativeName = "externalLinks/externalLink" + link.Number.ToString(CultureInfo.InvariantCulture) + ".xml", partName = "/xl/" + relativeName;
                package.CreateBinaryPart(partName, XlsbExternalLinkCodec.ProjectedContentType, link.Markup);
                foreach (Package.XlsbPackageRelationship relationship in link.Relationships) {
                    package.AddRelationship(partName, relationship.Type, relationship.Target, external: true, id: relationship.Id);
                }
                native.ProjectionPartUris[link.PartName] = partName;
                XlsbWorksheetMarkup.Append(references, "externalReference").SetAttribute(Relationships, "id",
                    package.AddRelationship(WorkbookPart, XlsbExternalLinkCodec.RelationshipType, relativeName));
            }
        }

        /// <summary>Writes the pivot caches and returns their projected parts by the names of the native ones.</summary>
        private static Dictionary<string, string> WritePivotCaches(OfficeOpcEditablePackage package, OfficeXmlNode workbook, XlsbWorkbook native) {
            var projected = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (native.PivotCaches.Count == 0) return projected;
            OfficeXmlNode entries = XlsbWorkbookMarkup.Add(workbook, OfficeIMO.Excel.Xlsb.Write.XlsbPivotCacheTable.ElementName);
            foreach (XlsbPivotCache cache in native.PivotCaches) {
                string suffix = (projected.Count + 1).ToString(CultureInfo.InvariantCulture) + ".xml", relativeName = "pivotCache/pivotCacheDefinition" + suffix, partName = "/xl/" + relativeName;
                package.CreateBinaryPart(partName, XlsbPivotCacheCodec.ProjectedDefinitionContentType, cache.Definition);
                if (cache.Records != null) {
                    string records = "pivotCacheRecords" + suffix, recordsPart = "/xl/pivotCache/" + records;
                    package.CreateBinaryPart(recordsPart, XlsbPivotCacheCodec.ProjectedRecordsContentType, cache.Records);
                    package.AddRelationship(partName, XlsbPivotCacheCodec.RecordsRelationshipType, records, id: cache.RecordsRelationshipId);
                    native.ProjectionPartUris[cache.RecordsPartName!] = recordsPart;
                }
                foreach (Package.XlsbPackageRelationship relationship in native.RelatedParts[cache.PartName].Relationships.Values) {
                    if (relationship.IsExternal) package.AddRelationship(partName, relationship.Type, relationship.Target, external: true, id: relationship.Id);
                }
                native.ProjectionPartUris[cache.PartName] = partName;
                projected.Add(cache.PartName, partName);
                OfficeXmlNode entry = XlsbWorksheetMarkup.Append(entries, "pivotCache");
                entry.SetUInt32Attribute("cacheId", cache.Id);
                entry.SetAttribute(Relationships, "id", package.AddRelationship(WorkbookPart, XlsbPivotCacheCodec.DefinitionRelationshipType, relativeName));
            }
            return projected;
        }

        private static void WritePivotTables(OfficeOpcEditablePackage package, string worksheet, XlsbSheet source, XlsbWorkbook native,
            Dictionary<string, string> caches, ref int index) {
            foreach (XlsbPivotTable table in source.PivotTables) {
                string partName = "/xl/pivotTables/pivotTable" + (++index).ToString(CultureInfo.InvariantCulture) + ".xml";
                package.CreateBinaryPart(partName, XlsbPivotTableCodec.ProjectedContentType, table.Definition);
                package.AddRelationship(partName, XlsbPivotCacheCodec.DefinitionRelationshipType, OfficeOpcPartNames.GetRelativeTarget(partName, caches[table.Cache.PartName]), id: table.CacheRelationshipId);
                package.AddRelationship(worksheet, XlsbPivotTableCodec.RelationshipType, OfficeOpcPartNames.GetRelativeTarget(worksheet, partName), id: table.RelationshipId);
                native.ProjectionPartUris[table.PartName] = partName;
            }
        }

        private static void WriteFilterControls(OfficeOpcEditablePackage package, string owner, OfficeXmlNode root,
            IReadOnlyCollection<XlsbFilterControlPart> controls, XlsbWorkbook native, Func<OfficeXmlNode> addExtensionList) {
            foreach (var group in controls.GroupBy(static control => control.Kind)) {
                group.Key.WriteMarkup(root, group.Select(control => {
                    int number = 1;
                    string partName;
                    do partName = "/" + control.Kind.PartNamePrefix + (number++).ToString(CultureInfo.InvariantCulture) + ".xml";
                    while (package.PartExists(partName));
                    package.CreateBinaryPart(partName, control.Kind.ProjectedContentType, control.Definition);
                    native.ProjectionPartUris[control.PartName] = partName;
                    return package.AddRelationship(owner, control.Kind.RelationshipType, OfficeOpcPartNames.GetRelativeTarget(owner, partName));
                }).ToArray(), addExtensionList);
            }
        }

        // The Excel model applies wrapping as it sets multiline text, then assigns the original
        // native style index. Retain the generated format in the stylesheet for both projections.
        private static bool TryRetainAutomaticWrapFormat(OfficeOpcEditablePackage package) {
            byte[] markup = package.ReadPartBytes(StylesPart);
            package.ReplacePart(StylesPart, markup, markup.Length);
            ExcelOwnedStyles? styles = ExcelOwnedStyles.Load(package, StylesPart);
            if (styles == null || styles.Apply(0, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.WrapText, true)) == null) return false;
            styles.Write();
            return true;
        }

        private static string[] NameSheetParts(IReadOnlyList<XlsbSheet> sheets) {
            var parts = new string[sheets.Count];
            int worksheetIndex = 0, chartIndex = 0;
            for (int index = 0; index < sheets.Count; index++) {
                parts[index] = sheets[index].IsChartSheet
                    ? "chartsheets/sheet" + (++chartIndex).ToString(CultureInfo.InvariantCulture) + ".xml"
                    : "worksheets/sheet" + (++worksheetIndex).ToString(CultureInfo.InvariantCulture) + ".xml";
            }
            return parts;
        }

        private static int ChooseVisibleTab(IReadOnlyList<XlsbSheet> sheets, int active) {
            if (sheets[active].State is not (1 or 2)) return active;
            for (int index = active + 1; index < sheets.Count; index++) {
                if (sheets[index].State is not (1 or 2)) return index;
            }
            for (int index = active - 1; index >= 0; index--) {
                if (sheets[index].State is not (1 or 2)) return index;
            }
            return active;
        }
    }
}

using System.IO.Compression;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private sealed class ExtendedWorkbookPackageModel {
            private ExtendedWorkbookPackageModel(
                IReadOnlyList<ExtendedPartModel> parts,
                IReadOnlyDictionary<ExcelPartRef, ExtendedPartModel> partMap,
                IReadOnlyList<ExtendedRelationshipModel> packageRelationships,
                string corePropertiesXml,
                string appPropertiesXml,
                DirectDataSetWorkbookModel? directDataSetModel,
                IReadOnlyDictionary<ExcelPartRef, DirectDataSetSheetModel> directWorksheetModels) {
                Parts = parts;
                PartMap = partMap;
                PackageRelationships = packageRelationships;
                CorePropertiesXml = corePropertiesXml;
                AppPropertiesXml = appPropertiesXml;
                DirectDataSetModel = directDataSetModel;
                DirectWorksheetModels = directWorksheetModels;
            }

            internal IReadOnlyList<ExtendedPartModel> Parts { get; }

            internal IReadOnlyDictionary<ExcelPartRef, ExtendedPartModel> PartMap { get; }

            internal IReadOnlyList<ExtendedRelationshipModel> PackageRelationships { get; }

            internal string CorePropertiesXml { get; }

            internal string AppPropertiesXml { get; }

            internal DirectDataSetWorkbookModel? DirectDataSetModel { get; }

            internal IReadOnlyDictionary<ExcelPartRef, DirectDataSetSheetModel> DirectWorksheetModels { get; }

            internal static bool TryCreate(ExcelDocument document, DirectDataSetWorkbookModel? directDataSetModel, out ExtendedWorkbookPackageModel model, out string? skipReason) {
                model = null!;
                skipReason = null;

                ExcelPartRef workbookPart = ExcelPartRef.Workbook(document);
                OfficeXmlNode workbook = workbookPart.Root;
                if (workbook.IsNone) {
                    skipReason = "Workbook is missing workbook XML.";
                    return false;
                }

                var rootReferences = document.ReadPackageRootReferenceRelationships().ToArray();
                if (document.HasPackageRootDataPartReferences() || document.HasPackageRootHyperlinks()) {
                    skipReason = "Package contains reference relationships outside the extended package writer surface.";
                    return false;
                }

                var parts = new List<ExtendedPartModel>();
                var partMap = new Dictionary<ExcelPartRef, ExtendedPartModel>();
                bool keepsBufferedComments = directDataSetModel?.Sheets.Any(static sheet => sheet.Table.CellValueBuffer != null) == true;
                if (!TryCollectPart(workbookPart, parts, partMap, out skipReason, keepsBufferedComments)) {
                    return false;
                }

                var rootParts = document.ReadPackageRootPartRelationships().ToArray();
                var packageRelationships = new List<ExtendedRelationshipModel> {
                    new ExtendedRelationshipModel(rootParts.First(pair => pair.Part == workbookPart).Id,
                        workbookPart.RelationshipType!, NormalizePackagePartPath(workbookPart.Uri), isExternal: false)
                };
                foreach (var (relationshipId, rootPart) in rootParts) {
                    if (rootPart == workbookPart || rootPart.Kind is ExcelPartKind.CoreProperties or ExcelPartKind.ApplicationProperties) continue;
                    if (!TryCollectPart(rootPart, parts, partMap, out skipReason)) return false;
                    packageRelationships.Add(new ExtendedRelationshipModel(relationshipId,
                        rootPart.RelationshipType!, NormalizePackagePartPath(rootPart.Uri), isExternal: false));
                }

                foreach (var (id, relationshipType, target, external) in rootReferences) {
                    packageRelationships.Add(new ExtendedRelationshipModel(
                        id, relationshipType, new Uri(target, UriKind.RelativeOrAbsolute).ToString(), external));
                }

                if (!packageRelationships.Any(static relationship => string.Equals(
                    relationship.RelationshipType,
                    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                    StringComparison.Ordinal))) {
                    packageRelationships.Add(new ExtendedRelationshipModel(
                        CreateRelationshipId(packageRelationships),
                        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                        "docProps/core.xml",
                        isExternal: false));
                }

                if (!packageRelationships.Any(static relationship => string.Equals(
                    relationship.RelationshipType,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
                    StringComparison.Ordinal))) {
                    packageRelationships.Add(new ExtendedRelationshipModel(
                        CreateRelationshipId(packageRelationships),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
                        "docProps/app.xml",
                        isExternal: false));
                }

                var directWorksheetModels = directDataSetModel == null
                    ? new Dictionary<ExcelPartRef, DirectDataSetSheetModel>(0)
                    : BuildDirectWorksheetModelMap(workbookPart, directDataSetModel);

                OfficeXmlNode app = document.GetMaterializedPropertiesPart(ExcelPartKind.ApplicationProperties).Root;
                string appPropertiesXml = app.Exists
                    ? "<?xml version=\"1.0\" encoding=\"utf-8\"?>" + ExcelPartRef.ReadMarkupText(app)
                    : CreateAppPropertiesXml();

                model = new ExtendedWorkbookPackageModel(
                    parts,
                    partMap,
                    packageRelationships,
                    document.CreateMaterializedCorePropertiesXml(),
                    appPropertiesXml,
                    directDataSetModel,
                    directWorksheetModels);
                return true;
            }

            private static IReadOnlyDictionary<ExcelPartRef, DirectDataSetSheetModel> BuildDirectWorksheetModelMap(
                ExcelPartRef workbookPart, DirectDataSetWorkbookModel directDataSetModel) {
                var map = new Dictionary<ExcelPartRef, DirectDataSetSheetModel>();
                if (directDataSetModel.Sheets.Count == 0) return map;
                var directSheetsByName = new Dictionary<string, DirectDataSetSheetModel>(StringComparer.Ordinal);
                foreach (DirectDataSetSheetModel sheet in directDataSetModel.Sheets) directSheetsByName[sheet.SheetName] = sheet;
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                foreach (OfficeXmlNode sheet in workbookPart.Root.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet")) {
                    string? name = sheet.Attribute("name");
                    string? id = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (name == null || id == null || !directSheetsByName.TryGetValue(name, out DirectDataSetSheetModel? sheetModel)) continue;
                    ExcelPartRef worksheetPart = workbookPart.GetRequiredPartById(id);
                    if (worksheetPart.Kind == ExcelPartKind.Worksheet) map[worksheetPart] = sheetModel;
                }
                return map;
            }

            private static string CreateRelationshipId(IReadOnlyList<ExtendedRelationshipModel> relationships) {
                for (int i = 1; ; i++) {
                    string id = "rId" + InvariantNumberText.Get(i);
                    if (!relationships.Any(relationship => string.Equals(relationship.Id, id, StringComparison.Ordinal))) {
                        return id;
                    }
                }
            }

            private static bool TryCollectPart(
                ExcelPartRef part,
                List<ExtendedPartModel> parts,
                Dictionary<ExcelPartRef, ExtendedPartModel> partMap,
                out string? skipReason,
                bool keepsBufferedComments = false) {
                skipReason = null;

                if (partMap.ContainsKey(part)) {
                    return true;
                }

                if (part.HasDataPartReferences) {
                    skipReason = "Part '" + part.Uri + "' contains data-part relationships outside the extended package writer surface.";
                    return false;
                }

                string path = NormalizePackagePartPath(part.Uri);
                ExtendedPartModel model;
                PivotXml.Element? pivot = part.ReadLoadedPivotRootForSave();
                if (part.Kind == ExcelPartKind.WorkbookStyles) {
                    ExcelStylesheet? stylesheet = ReadStylesForExtendedSave(part);
                    if (stylesheet == null) {
                        skipReason = "Part '" + part.Uri + "' has no workbook stylesheet.";
                        return false;
                    }
                    model = new ExtendedPartModel(part, path, part.ContentType, rootElement: default, copyRawPart: false, stylesheet: stylesheet);
                } else if (pivot != null) {
                    model = new ExtendedPartModel(part, path, part.ContentType, rootElement: default, copyRawPart: false, pivotRoot: pivot);
                } else if (TryCopyRawSupportedPart(part, path, out var rawModel)) {
                    model = rawModel;
                } else if (keepsBufferedComments && part.Kind == ExcelPartKind.WorksheetComments && part.Root is { Exists: true } comments) {
                    model = new ExtendedPartModel(part, path, part.ContentType, comments, copyRawPart: false);
                } else {
                    if (!TryGetSupportedRootElement(part, out var rootElement, out skipReason)) {
                        return false;
                    }

                    model = new ExtendedPartModel(part, path, part.ContentType, rootElement, copyRawPart: false);
                }

                parts.Add(model);
                partMap[part] = model;

                foreach (var child in part.Parts) {
                    if (!TryCollectPart(child.Part, parts, partMap, out skipReason, keepsBufferedComments)) {
                        return false;
                    }
                }

                return true;
            }
        }

        private sealed class ExtendedPartModel {
            internal ExtendedPartModel(ExcelPartRef part, string path, string contentType, OfficeXmlNode rootElement, bool copyRawPart, ExcelStylesheet? stylesheet = null, PivotXml.Element? pivotRoot = null) {
                Part = part;
                Path = path;
                ContentType = contentType;
                RootElement = rootElement;
                CopyRawPart = copyRawPart;
                Stylesheet = stylesheet;
                PivotRoot = pivotRoot;
            }

            internal ExcelPartRef Part { get; }

            internal string Path { get; }

            internal string ContentType { get; }

            internal OfficeXmlNode RootElement { get; }

            internal bool CopyRawPart { get; }

            internal ExcelStylesheet? Stylesheet { get; }
            internal PivotXml.Element? PivotRoot { get; }
        }

        private sealed class ExtendedRelationshipModel {
            internal ExtendedRelationshipModel(string id, string relationshipType, string target, bool isExternal) {
                Id = id;
                RelationshipType = relationshipType;
                Target = target;
                IsExternal = isExternal;
            }

            internal string Id { get; }

            internal string RelationshipType { get; }

            internal string Target { get; }

            internal bool IsExternal { get; }
        }

        private static bool TryGetSupportedRootElement(ExcelPartRef part, out OfficeXmlNode rootElement, out string? skipReason) {
            skipReason = null;
            rootElement = part.Kind is ExcelPartKind.Workbook or ExcelPartKind.Worksheet or ExcelPartKind.SharedStrings
                or ExcelPartKind.CustomProperties or ExcelPartKind.Theme or ExcelPartKind.Drawings or ExcelPartKind.Chart
                or ExcelPartKind.Table or ExcelPartKind.ThreadedComments or ExcelPartKind.WorkbookPeople
                ? part.Root : default;

            if (rootElement.IsNone) {
                skipReason = "Part '" + part.Uri + "' is outside the extended package writer surface.";
                return false;
            }

            if (HasMaterializedUnknownDescendants(rootElement)) {
                skipReason = "Part '" + part.Uri + "' contains unknown Open XML elements.";
                return false;
            }
            if (part.TryGetWorksheetGrid(out ExcelWorksheetGrid grid)
                && HasUnknownGridElements(grid)) {
                skipReason = "Part '" + part.Uri + "' contains unknown Open XML elements.";
                return false;
            }

            return true;
        }

        private static bool HasUnknownGridElements(ExcelWorksheetGrid grid) {
            const int spreadsheet = Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
            if (ExcelGridMarkup.ChildCount(grid.RootBesideVirtualRows) + grid.VirtualRowCount != grid.Rows.Count) return true;
            foreach (ExcelGridRow row in grid.Rows) {
                if (row.IsVirtual) continue;
                if (ExcelGridMarkup.ChildCount(row.Markup) != row.MarkupCellsBesideStoredFormulas.Count) return true;
                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    foreach (var element in cell.Markup.Children()) {
                        if (element.NamespaceId != spreadsheet || element.LocalName is not ("f" or "v" or "is" or "extLst")) return true;
                    }
                }
            }
            return false;
        }

        private static bool TryCopyRawSupportedPart(ExcelPartRef part, string path, out ExtendedPartModel model) {
            model = null!;
            if (part.IsRootLoaded && part.Kind is not (ExcelPartKind.ChartStyle or ExcelPartKind.ChartColorStyle)
                && !part.IsOwnedPivotPart) return false;

            using (var source = part.OpenRead()) {
                if (source.CanSeek && source.Length == 0) {
                    return false;
                }
            }

            model = new ExtendedPartModel(part, path, part.ContentType, rootElement: default, copyRawPart: true);
            return true;
        }

        private static string NormalizePackagePartPath(Uri uri) {
            string path = uri.OriginalString.Replace('\\', '/');
            if (path.StartsWith("/", StringComparison.Ordinal)) {
                path = path.Substring(1);
            }

            return path;
        }

        private static string GetRelationshipsPath(string partPath) {
            int slash = partPath.LastIndexOf('/');
            if (slash < 0) {
                return "_rels/" + partPath + ".rels";
            }

            return partPath.Substring(0, slash + 1) + "_rels/" + partPath.Substring(slash + 1) + ".rels";
        }

        private static string GetRelativeTargetPath(string sourcePath, string targetPath) {
            int slash = sourcePath.LastIndexOf('/');
            string sourceDirectory = slash < 0 ? string.Empty : sourcePath.Substring(0, slash + 1);
            var sourceUri = new Uri("x:///" + sourceDirectory, UriKind.Absolute);
            var targetUri = new Uri("x:///" + targetPath, UriKind.Absolute);
            return Uri.UnescapeDataString(sourceUri.MakeRelativeUri(targetUri).ToString());
        }

        private static void WriteExtendedContentTypesEntry(ExcelPackageArchive archive, IReadOnlyList<ExtendedPartModel> parts, bool includeDirectStyles, bool includeDirectSharedStrings) {
            var builder = new System.Text.StringBuilder(768 + parts.Count * 180);
            builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            builder.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            builder.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            builder.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            builder.Append("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
            builder.Append("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
            if (includeDirectStyles && !parts.Any(static part => string.Equals(part.Path, "xl/styles.xml", StringComparison.Ordinal))) {
                builder.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            }

            if (includeDirectSharedStrings && !parts.Any(static part => string.Equals(part.Path, "xl/sharedStrings.xml", StringComparison.Ordinal))) {
                builder.Append("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
            }

            foreach (var part in parts.OrderBy(static item => item.Path, StringComparer.Ordinal)) {
                builder.Append("<Override PartName=\"/");
                AppendXmlEscaped(builder, part.Path);
                builder.Append("\" ContentType=\"");
                AppendXmlEscaped(builder, part.ContentType);
                builder.Append("\"/>");
            }

            builder.Append("</Types>");
            WriteTextEntry(archive, "[Content_Types].xml", builder.ToString());
        }

        private static void WriteExtendedRelationshipsEntry(ExcelPackageArchive archive, string path, IReadOnlyList<ExtendedRelationshipModel> relationships) {
            var builder = new System.Text.StringBuilder(160 + relationships.Count * 220);
            builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            builder.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            foreach (var relationship in relationships.OrderBy(static item => item.Id, StringComparer.Ordinal)) {
                builder.Append("<Relationship Id=\"");
                AppendXmlEscaped(builder, relationship.Id);
                builder.Append("\" Type=\"");
                AppendXmlEscaped(builder, relationship.RelationshipType);
                builder.Append("\" Target=\"");
                AppendXmlEscaped(builder, relationship.Target);
                builder.Append('"');
                if (relationship.IsExternal) {
                    builder.Append(" TargetMode=\"External\"");
                }

                builder.Append("/>");
            }

            builder.Append("</Relationships>");
            WriteTextEntry(archive, path, builder.ToString());
        }
    }
}

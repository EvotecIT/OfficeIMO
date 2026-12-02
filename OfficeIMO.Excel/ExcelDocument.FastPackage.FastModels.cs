using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private static class FastWorkbookPackageWriter {
            internal static void Write(Stream destination, FastWorkbookPackageModel model, CancellationToken ct) {
                using (ExcelPackageArchive archive = ExcelPackageArchive.Create(destination)) {
                    ct.ThrowIfCancellationRequested();
                    WriteContentTypesEntry(archive, model.WorkbookContentType, model.HasStyles, model.HasSharedStrings, model.HasCustomProperties, model.Worksheets.Count, model.Tables.Count);
                    ct.ThrowIfCancellationRequested();
                    WriteTextEntry(archive, "_rels/.rels", CreatePackageRelationshipsXml(model.HasCustomProperties));
                    WriteCorePropertiesEntry(archive);
                    WriteAppPropertiesEntry(archive);
                    if (model.CustomProperties.Exists) {
                        WritePartMarkupEntry(archive, "docProps/custom.xml", model.CustomProperties);
                    }

                    ct.ThrowIfCancellationRequested();
                    WriteWorkbookEntry(archive, model);
                    WriteWorkbookRelationshipsEntry(archive, model.Worksheets, model.HasStyles, model.HasSharedStrings);
                    if (model.Stylesheet != null) {
                        WriteRawPartEntry(archive, "xl/styles.xml", model.Stylesheet);
                    }

                    if (model.HasSharedStrings) {
                        WritePartMarkupEntry(archive, "xl/sharedStrings.xml", model.SharedStrings, preserveLineEndings: true);
                    }

                    foreach (var worksheet in model.Worksheets) {
                        ct.ThrowIfCancellationRequested();
                        WriteWorksheetEntry(archive, worksheet);
                        if (worksheet.HasRelationships) {
                            WriteWorksheetRelationshipsEntry(archive, worksheet);
                        }
                    }

                    for (int i = 0; i < model.Tables.Count; i++) {
                        ct.ThrowIfCancellationRequested();
                        WriteTextEntry(
                            archive,
                            "xl/tables/table" + InvariantNumberText.Get(i + 1) + ".xml",
                            "<?xml version=\"1.0\" encoding=\"utf-8\"?>" + ExcelPartRef.ReadMarkupText(model.Tables[i]));
                    }
                }
            }

            private static string CreatePackageRelationshipsXml(bool hasCustomProperties) {
                var builder = new System.Text.StringBuilder(384);
                builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
                builder.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                builder.Append("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>");
                builder.Append("<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>");
                builder.Append("<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>");
                if (hasCustomProperties) {
                    builder.Append("<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/>");
                }

                builder.Append("</Relationships>");
                return builder.ToString();
            }
        }

        private sealed class FastWorkbookPackageModel {
            private FastWorkbookPackageModel(
                string workbookContentType,
                IReadOnlyList<FastWorksheetPackageModel> worksheets,
                byte[]? stylesheet,
                OfficeXmlNode sharedStrings,
                IReadOnlyList<OfficeXmlNode> tables,
                OfficeXmlNode fileVersion,
                OfficeXmlNode fileSharing,
                OfficeXmlNode workbookProperties,
                OfficeXmlNode workbookProtection,
                OfficeXmlNode bookViews,
                OfficeXmlNode definedNames,
                OfficeXmlNode calculationProperties,
                OfficeXmlNode customProperties) {
                WorkbookContentType = workbookContentType;
                Worksheets = worksheets;
                Stylesheet = stylesheet;
                SharedStrings = sharedStrings;
                Tables = tables;
                FileVersion = fileVersion;
                FileSharing = fileSharing;
                WorkbookProperties = workbookProperties;
                WorkbookProtection = workbookProtection;
                BookViews = bookViews;
                DefinedNames = definedNames;
                CalculationProperties = calculationProperties;
                CustomProperties = customProperties;
            }

            private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

            internal IReadOnlyList<FastWorksheetPackageModel> Worksheets { get; }

            internal string WorkbookContentType { get; }

            internal byte[]? Stylesheet { get; }

            internal bool HasStyles => Stylesheet != null;

            internal OfficeXmlNode SharedStrings { get; }

            internal bool HasSharedStrings => SharedStrings.Child(Spreadsheet, "si").Exists;

            internal IReadOnlyList<OfficeXmlNode> Tables { get; }

            internal OfficeXmlNode FileVersion { get; }

            internal OfficeXmlNode FileSharing { get; }

            internal OfficeXmlNode WorkbookProperties { get; }

            internal OfficeXmlNode WorkbookProtection { get; }

            internal OfficeXmlNode BookViews { get; }

            internal OfficeXmlNode DefinedNames { get; }

            internal OfficeXmlNode CalculationProperties { get; }

            internal OfficeXmlNode CustomProperties { get; }

            internal bool HasCustomProperties => CustomProperties.Child(OfficeXmlNamespaces.CustomProperties, "property").Exists;

            internal static bool TryCreate(ExcelDocument document, out FastWorkbookPackageModel model, out string? skipReason) {
                model = null!;
                skipReason = null;

                ExcelPartRef workbookPart = ExcelPartRef.Workbook(document);
                OfficeXmlNode workbook = workbookPart.Root;
                OfficeXmlNode sheetList = workbook.Child(Spreadsheet, "sheets");
                if (sheetList.IsNone) {
                    skipReason = "Workbook is missing sheets.";
                    return false;
                }

                if (!CanWriteMaterializedSimplePackage(document, workbookPart, out skipReason)) return false;

                var sheets = sheetList.Children(Spreadsheet, "sheet").ToList();
                if (sheets.Count == 0 || sheets.Any(sheet => sheet.Attribute(OfficeXmlNamespaces.Relationships, "id") == null)) {
                    skipReason = "Workbook has no sheets or has sheets without relationships.";
                    return false;
                }

                if (workbookPart.FirstPartOfKind(ExcelPartKind.CalculationChain).Exists) {
                    skipReason = "Workbook contains a calculation chain part.";
                    return false;
                }

                if (GetMaterializedMiscChildName(workbook) is string misc) {
                    skipReason = "Workbook contains unsupported workbook-level element '" + misc + "'.";
                    return false;
                }

                foreach (OfficeXmlNode child in workbook.Children()) {
                    if (child.NamespaceId != Spreadsheet || IsMaterializedUnknownElement(child)
                        || child.LocalName is not ("fileVersion" or "fileSharing" or "workbookPr"
                            or "workbookProtection" or "bookViews" or "sheets" or "definedNames" or "calcPr")) {
                        skipReason = "Workbook contains unsupported workbook-level element '" + child.LocalName + "'.";
                        return false;
                    }
                }

                if (HasMaterializedUnknownDescendants(workbook)) {
                    skipReason = "Workbook contains unknown Open XML elements.";
                    return false;
                }

                if (workbookPart.FirstPartOfKind(ExcelPartKind.Theme).Exists) {
                    skipReason = "Workbook contains a theme part.";
                    return false;
                }

                var worksheets = new List<FastWorksheetPackageModel>(sheets.Count);
                var tables = new List<OfficeXmlNode>();
                var expectedWorkbookParts = new HashSet<ExcelPartRef>();
                ExcelPartRef stylesPart = workbookPart.FirstPartOfKind(ExcelPartKind.WorkbookStyles);
                ExcelPartRef stringsPart = workbookPart.FirstPartOfKind(ExcelPartKind.SharedStrings);
                if (stylesPart.Exists) expectedWorkbookParts.Add(stylesPart);
                if (stringsPart.Exists) expectedWorkbookParts.Add(stringsPart);
                int tableIndex = 1;
                for (int sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++) {
                    var sheet = sheets[sheetIndex];
                    string relationshipId = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id")!;
                    ExcelPartRef worksheetPart = workbookPart.GetRequiredPartById(relationshipId);
                    if (worksheetPart.Kind != ExcelPartKind.Worksheet) {
                        skipReason = "Workbook sheet relationship does not target a worksheet part.";
                        return false;
                    }

                    ExcelSheet worksheetOwner = document.GetMaterializedSaveWorksheet(sheet);
                    ExcelWorksheetGrid grid = worksheetOwner.GetOrCreateSheetData();
                    OfficeXmlNode worksheet = grid.Metadata;
                    if (worksheet.IsNone) {
                        skipReason = "Worksheet part is missing worksheet XML.";
                        return false;
                    }

                    if (!CanWriteSimpleWorksheet(worksheetPart, worksheet, grid, out skipReason)) {
                        return false;
                    }

                    expectedWorkbookParts.Add(worksheetPart);

                    var tablePartPaths = new Dictionary<string, string>(StringComparer.Ordinal);
                    foreach (ExcelPartRef tableDefinition in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                        OfficeXmlNode table = tableDefinition.Root;
                        if (table.IsNone) {
                            skipReason = "Worksheet table definition is missing table XML.";
                            return false;
                        }

                        tables.Add(table);
                        string relId = worksheetPart.GetIdOfPart(tableDefinition)!;
                        tablePartPaths[relId] = "../tables/table" + InvariantNumberText.Get(tableIndex) + ".xml";
                        tableIndex++;
                    }

                    var hyperlinkRelationships = worksheetPart.Hyperlinks()
                        .Select(relationship => new FastHyperlinkRelationshipModel(
                            relationship.Id,
                            relationship.Target.ToString(),
                            relationship.IsExternal))
                        .ToList();

                    worksheets.Add(new FastWorksheetPackageModel(
                        sheet.Attribute("name") ?? "Sheet" + InvariantNumberText.Get(sheetIndex + 1),
                        sheet.Attribute("sheetId") is string sheetId ? XmlConvert.ToUInt32(sheetId) : (uint)(sheetIndex + 1),
                        ReadMaterializedSheetStateText(sheet),
                        "rId" + InvariantNumberText.Get(sheetIndex + 1),
                        "xl/worksheets/sheet" + InvariantNumberText.Get(sheetIndex + 1) + ".xml",
                        "xl/worksheets/_rels/sheet" + InvariantNumberText.Get(sheetIndex + 1) + ".xml.rels",
                        worksheet,
                        grid,
                        tablePartPaths,
                        hyperlinkRelationships));
                }

                if (!HasOnlyExpectedChildParts(workbookPart.Parts.Select(static pair => pair.Part), expectedWorkbookParts, "Workbook", out skipReason)
                    || HasUnsupportedReferenceRelationships(workbookPart, allowHyperlinks: false, "Workbook", out skipReason)) {
                    return false;
                }

                foreach (ExcelPartRef leafPart in expectedWorkbookParts.Where(static part => part.Kind is ExcelPartKind.WorkbookStyles or ExcelPartKind.SharedStrings)) {
                    if (!HasOnlyExpectedChildParts(leafPart.Parts.Select(static pair => pair.Part), Array.Empty<ExcelPartRef>(), "Workbook part '" + leafPart.Uri + "'", out skipReason)
                        || HasUnsupportedReferenceRelationships(leafPart, allowHyperlinks: false, "Workbook part '" + leafPart.Uri + "'", out skipReason)) {
                        return false;
                    }
                }

                OfficeXmlNode sharedStrings = stringsPart.Root;
                if (HasMaterializedUnknownDescendants(sharedStrings)) {
                    skipReason = "Workbook shared strings contain unknown Open XML elements.";
                    return false;
                }

                OfficeXmlNode customProperties = document.GetMaterializedPropertiesPart(ExcelPartKind.CustomProperties).Root;
                if (HasMaterializedUnknownDescendants(customProperties)) {
                    skipReason = "Workbook custom properties contain unknown Open XML elements.";
                    return false;
                }

                model = new FastWorkbookPackageModel(
                    workbookPart.ContentType,
                    worksheets,
                    ReadStylesForFastSave(workbookPart),
                    sharedStrings,
                    tables,
                    workbook.Child(Spreadsheet, "fileVersion"),
                    workbook.Child(Spreadsheet, "fileSharing"),
                    workbook.Child(Spreadsheet, "workbookPr"),
                    workbook.Child(Spreadsheet, "workbookProtection"),
                    workbook.Child(Spreadsheet, "bookViews"),
                    workbook.Child(Spreadsheet, "definedNames"),
                    workbook.Child(Spreadsheet, "calcPr"),
                    customProperties);
                return true;
            }
        }

        private sealed class FastWorksheetPackageModel {
            internal FastWorksheetPackageModel(
                string sheetName,
                uint sheetId,
                string? sheetState,
                string workbookRelationshipId,
                string worksheetPath,
                string relationshipsPath,
                OfficeXmlNode worksheet,
                ExcelWorksheetGrid grid,
                IReadOnlyDictionary<string, string> tablePartPaths,
                IReadOnlyList<FastHyperlinkRelationshipModel> hyperlinkRelationships) {
                SheetName = sheetName;
                SheetId = sheetId;
                SheetState = sheetState;
                WorkbookRelationshipId = workbookRelationshipId;
                WorksheetPath = worksheetPath;
                RelationshipsPath = relationshipsPath;
                Worksheet = worksheet;
                Grid = grid;
                TablePartPaths = tablePartPaths;
                HyperlinkRelationships = hyperlinkRelationships;
            }

            internal string SheetName { get; }

            internal uint SheetId { get; }

            internal string? SheetState { get; }

            internal string WorkbookRelationshipId { get; }

            internal string WorksheetPath { get; }

            internal string RelationshipsPath { get; }

            internal OfficeXmlNode Worksheet { get; }

            internal ExcelWorksheetGrid Grid { get; }

            internal IReadOnlyDictionary<string, string> TablePartPaths { get; }

            internal IReadOnlyList<FastHyperlinkRelationshipModel> HyperlinkRelationships { get; }

            internal bool HasRelationships => TablePartPaths.Count > 0 || HyperlinkRelationships.Count > 0;

            internal bool RequiresRelationshipNamespace
                => HasRelationships || Worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "drawing").HasAttribute(OfficeXmlNamespaces.Relationships, "id");
        }

        private sealed class FastHyperlinkRelationshipModel {
            internal FastHyperlinkRelationshipModel(string id, string target, bool isExternal) {
                Id = id;
                Target = target;
                IsExternal = isExternal;
            }

            internal string Id { get; }

            internal string Target { get; }

            internal bool IsExternal { get; }
        }
    }
}

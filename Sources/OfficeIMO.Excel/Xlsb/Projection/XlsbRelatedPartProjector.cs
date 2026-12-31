using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Projection;

/// <summary>Projects charts, themes and VBA carriers using their original bounded part graph, without executing linked content.</summary>
internal sealed class XlsbRelatedPartProjector {
    private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private readonly ExcelDocument _document;
    private readonly XlsbWorkbook _workbook;
    private readonly System.Threading.CancellationToken _cancellationToken;
    private readonly Dictionary<string, ExcelPartRef> _copied = new(StringComparer.OrdinalIgnoreCase);

    internal XlsbRelatedPartProjector(ExcelDocument document, XlsbWorkbook workbook, System.Threading.CancellationToken cancellationToken) {
        _document = document; _workbook = workbook; _cancellationToken = cancellationToken;
    }

    internal void ProjectChartSheet(XlsbSheet source) {
        const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        ExcelPartRef part = workbook.AddNewPart(ExcelPartKind.Chartsheet);
        foreach ((string id, string partName, string type) in XlsbOwnedWorksheetMarkup.ChartSheetParts(source)) Copy(part, partName, type, id);
        OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), spreadsheet, "chartsheet");
        var chartsheet = new OfficeXmlNode(tree, tree.Root);
        XlsbOwnedWorksheetMarkup.WriteChartSheetMarkup(chartsheet, source, source.TabSelected == true);
        part.Feed(chartsheet.OuterXmlPreservingMarkup());

        OfficeXmlNode root = workbook.Root;
        OfficeXmlNode sheets = XlsbWorkbookMarkup.Child(root, "sheets");
        if (sheets.IsNone) sheets = XlsbWorkbookMarkup.Add(root, "sheets");
        uint maximumId = 0;
        foreach (OfficeXmlNode sheet in sheets.Children(spreadsheet, "sheet")) maximumId = Math.Max(maximumId, sheet.UInt32Attribute("sheetId") ?? 0U);
        uint nextId = maximumId + 1U;
        OfficeXmlNode entry = XlsbWorksheetMarkup.Append(sheets, "sheet");
        entry.SetAttribute("name", source.Name);
        entry.SetUInt32Attribute("sheetId", nextId);
        entry.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbook.GetIdOfPart(part));
        if (source.State is 1 or 2) entry.SetAttribute("state", source.State == 1 ? "hidden" : "veryHidden");
    }

    /// <summary>Projects a worksheet's drawing graph under the same relationship id the native BrtDrawing uses.</summary>
    internal void ProjectWorksheetDrawing(ExcelSheet target, XlsbSheet source) {
        if (source.DrawingPartName == null || source.DrawingRelationshipId == null) return;
        var relationship = source.Relationships[source.DrawingRelationshipId];
        Copy(ExcelPartRef.Worksheet(target), source.DrawingPartName, relationship.Type, source.DrawingRelationshipId);
        OfficeXmlNode worksheet = target.WorksheetMetadataRoot;
        if (worksheet.IsNone) throw new InvalidDataException($"Worksheet '{target.Name}' has no worksheet root.");
        XlsbWorksheetMarkup.Append(worksheet, "drawing").SetAttribute(OfficeXmlNamespaces.Relationships, "id", source.DrawingRelationshipId);
    }

    /// <summary>
    /// Records which document parts hold the related parts of <paramref name="workbook"/>, the package just written from
    /// <paramref name="document"/>. The links of a worksheet are matched by kind and order, and the parts below them by relationship id.
    /// </summary>
    internal static void MapRelatedParts(ExcelDocument document, XlsbWorkbook workbook) {
        MapInOrder(workbook, workbook.PersonParts.Select(static part => part.PartName), ExcelPartRef.Workbook(document).PartsOfKind(ExcelPartKind.WorkbookPeople));
        // Links follow the order of their numbers. With one left out, the positions no longer say which is which.
        ExcelPartRef[] links = document.ExternalLinkParts().Select(static link => link.Part).ToArray();
        for (int index = 0; index < links.Length && links.Length == workbook.ExternalLinks.Count; index++) {
            workbook.ProjectionPartUris[workbook.ExternalLinks[index].PartName] = links[index].Name;
        }
        MapPivotCaches(document, workbook);
        if (workbook.FilterControls.Count != 0) {
            Dictionary<string, ExcelPartRef> caches = Write.XlsbFilterControlTable.CachesByName(document);
            foreach (XlsbFilterControlPart cache in workbook.FilterControls) {
                if (caches.TryGetValue(Write.XlsbFilterControlTable.ReadName(cache.Definition), out ExcelPartRef part)) workbook.ProjectionPartUris[cache.PartName] = part.Name;
            }
        }
        foreach ((_, string type, string partName) in workbook.RichValueParts) {
            ExcelPartRef part = ExcelPartRef.Workbook(document).Parts.Select(static pair => pair.Part).FirstOrDefault(part => part.NormalizedRelationshipType == type);
            if (workbook.CarriedRichValues != null && part.Exists) MapGraph(workbook, partName, part, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        }
        foreach ((string name, _, ExcelPartRef part) in Write.XlsbTabOrder.Read(document)) {
            XlsbSheet? source = workbook.Sheets.FirstOrDefault(item => item.IsChartSheet && item.Name == name);
            if (source == null || part.Kind != ExcelPartKind.Chartsheet) continue;
            // The settings of the chart sheet name its parts by id; look them up in the document's own markup.
            foreach ((_, string partName, string type) in XlsbOwnedWorksheetMarkup.ChartSheetParts(source)) {
                ExcelPartRef target = part.Parts.Select(static pair => pair.Part).FirstOrDefault(item => item.NormalizedRelationshipType == type);
                if (target.Exists) MapGraph(workbook, partName, target, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
            }
        }
        foreach (XlsbSheet source in workbook.Worksheets) {
            ExcelSheet? sheet = document.Sheets.FirstOrDefault(item => item.Name == source.Name);
            if (sheet == null) continue;
            ExcelPartRef worksheet = ExcelPartRef.Worksheet(sheet);
            Map(source.DrawingPartName, "drawing", ExcelPartKind.Drawings);
            Map(source.Comments?.VmlPartName, "legacyDrawing", ExcelPartKind.VmlDrawing);
            Map(source.HeaderPicturesPartName, Write.XlsbWorksheetHeaderPictures.ElementName, ExcelPartKind.VmlDrawing);
            MapInOrder(workbook, source.ThreadedCommentParts.Select(static part => part.PartName), worksheet.PartsOfKind(ExcelPartKind.ThreadedComments));

            foreach (ExcelPartRef table in worksheet.PartsOfKind(ExcelPartKind.Pivot)) {
                string name = Write.XlsbPivotCacheTable.ReadName(table);
                if (source.PivotTables.Find(item => item.Name == name) is { } match) workbook.ProjectionPartUris[match.PartName] = table.Name;
            }
            foreach (XlsbFilterControlPart control in source.FilterControls) {
                // A worksheet has one part for each list.
                string? id = control.Kind.ReadMarkup(sheet.WorksheetMetadataRoot).FirstOrDefault();
                if (worksheet.GetPartById(id) is { Exists: true } part) workbook.ProjectionPartUris[control.PartName] = part.Name;
            }

            void Map(string? sourceName, string element, ExcelPartKind kind) {
                if (sourceName == null) return;
                OfficeXmlNode reference = sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, element);
                ExcelPartRef part = worksheet.GetPartById(reference.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                if (part.Kind == kind) MapGraph(workbook, sourceName, part, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
            }
        }
    }

    private static void MapPivotCaches(ExcelDocument document, XlsbWorkbook workbook) {
        if (workbook.PivotCaches.Count == 0) return;
        ExcelPartRef owner = ExcelPartRef.Workbook(document);
        foreach (OfficeXmlNode entry in XlsbWorkbookMarkup.Child(owner.Root, Write.XlsbPivotCacheTable.ElementName).Children(OfficeXmlNamespaces.SpreadsheetML, "pivotCache")) {
            XlsbPivotCache? cache = workbook.PivotCaches.Find(item => item.Id == entry.UInt32Attribute("cacheId"));
            ExcelPartRef part = owner.GetPartById(entry.Attribute(OfficeXmlNamespaces.Relationships, "id"));
            if (cache != null && part.Exists) MapGraph(workbook, cache.PartName, part, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        }
    }

    private static void MapInOrder(XlsbWorkbook workbook, IEnumerable<string> sourceNames, IEnumerable<ExcelPartRef> parts) {
        foreach (var (name, part) in sourceNames.Zip(parts, static (name, part) => (name, part)))
            MapGraph(workbook, name, part, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
    }

    private static void MapGraph(XlsbWorkbook workbook, string sourceName, ExcelPartRef part, HashSet<string> visited) {
        if (!visited.Add(sourceName) || !workbook.RelatedParts.TryGetValue(sourceName, out var source)) return;
        workbook.ProjectionPartUris[sourceName] = part.Name;
        foreach (var relationship in source.Relationships.Values) {
            if (!relationship.IsPart) continue;
            ExcelPartRef child = part.GetPartById(relationship.Id);
            if (child.Exists) MapGraph(workbook, XlsbPackagePartReader.ResolveTarget(sourceName, relationship.Target), child, visited);
        }
    }

    internal void ProjectTheme() {
        if (_workbook.ThemePartName == null) return;
        string sourceName = _workbook.ThemePartName;
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        if (workbook.Theme.Exists) workbook.DeletePart(workbook.Theme);
        ExcelPartRef part = workbook.AddNewPart(ExcelPartKind.Theme);
        part.Feed(_workbook.RelatedParts[sourceName].Bytes);
        _copied.Add(sourceName, part);
        _workbook.ProjectionPartUris[sourceName] = part.Name;
        CopyRelationships(part, sourceName);
    }

    internal void ProjectVba() {
        if (_workbook.VbaProjectPartName == null) return;
        string sourceName = _workbook.VbaProjectPartName;
        _document.SetVbaProjectBytes(_workbook.RelatedParts[sourceName].Bytes);
        const string vba = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        ExcelPartRef part = ExcelPartRef.Workbook(_document).Parts.First(pair => pair.Part.RelationshipType == vba).Part;
        _copied.Add(sourceName, part);
        _workbook.ProjectionPartUris[sourceName] = part.Name;
        CopyRelationships(part, sourceName);
    }

    internal void ProjectCustomXml() {
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        foreach (string partName in _workbook.CustomXmlParts) Copy(workbook, partName, Write.XlsbWorkbookRelatedPartWriter.CustomXmlRelationshipType, null);
    }

    /// <summary>Projects the links to other workbooks. Formulas refer to them by number, so call this before any formula is set.</summary>
    internal void ProjectExternalLinks() {
        if (_workbook.ExternalLinks.Count == 0) return;
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        OfficeXmlNode references = XlsbWorkbookMarkup.Add(workbook.Root, "externalReferences");
        foreach (XlsbExternalLink link in _workbook.ExternalLinks) {
            ExcelPartRef part = workbook.AddExternalWorkbookPart();
            part.Feed(link.Markup);
            foreach (XlsbPackageRelationship relationship in link.Relationships) {
                part.AddExternalReference(relationship.Type, ExcelPartRef.ToUri(relationship.Target), relationship.Id);
            }
            _workbook.ProjectionPartUris[link.PartName] = part.Name;
            XlsbWorksheetMarkup.Append(references, "externalReference").SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbook.GetIdOfPart(part));
        }
    }

    /// <summary>Projects the pivot caches, which the pivot tables of the worksheets refer to.</summary>
    internal void ProjectPivotCaches() {
        if (_workbook.PivotCaches.Count == 0) return;
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        OfficeXmlNode entries = XlsbWorkbookMarkup.Add(workbook.Root, Write.XlsbPivotCacheTable.ElementName);
        foreach (XlsbPivotCache cache in _workbook.PivotCaches) {
            ExcelPartRef part = workbook.AddNewPart(ExcelPartKind.PivotCacheDefinition);
            part.Feed(cache.Definition);
            _workbook.ProjectionPartUris[cache.PartName] = part.Name;
            if (cache.Records != null) {
                ExcelPartRef records = part.AddNewPart(ExcelPartKind.PivotCacheRecords, cache.RecordsRelationshipId);
                records.Feed(cache.Records);
                _workbook.ProjectionPartUris[cache.RecordsPartName!] = records.Name;
            }
            foreach (XlsbPackageRelationship relationship in _workbook.RelatedParts[cache.PartName].Relationships.Values) {
                if (relationship.IsExternal) part.AddExternalReference(relationship.Type, ExcelPartRef.ToUri(relationship.Target), relationship.Id);
            }
            OfficeXmlNode entry = XlsbWorksheetMarkup.Append(entries, "pivotCache");
            entry.SetUInt32Attribute("cacheId", cache.Id);
            entry.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbook.GetIdOfPart(part));
            _copied.Add(cache.PartName, part);
        }
    }

    internal void ProjectPivotTables(ExcelSheet target, XlsbSheet source) {
        foreach (XlsbPivotTable table in source.PivotTables) {
            ExcelPartRef part = ExcelPartRef.Worksheet(target).AddNewPart(ExcelPartKind.Pivot, table.RelationshipId);
            part.Feed(table.Definition);
            part.AddRelatedPart(_copied[table.Cache.PartName], table.CacheRelationshipId);
            _workbook.ProjectionPartUris[table.PartName] = part.Name;
        }
    }

    /// <summary>Projects the slicer and timeline caches, which refer to pivot tables and tables by number.</summary>
    internal void ProjectFilterControlCaches() {
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        ProjectFilterControls(workbook, workbook.Root, _workbook.FilterControls, () => XlsbWorkbookMarkup.Add(workbook.Root, "extLst"));
    }

    internal void ProjectFilterControls(ExcelSheet target, XlsbSheet source) {
        OfficeXmlNode worksheet = target.WorksheetMetadataRoot;
        ProjectFilterControls(ExcelPartRef.Worksheet(target), worksheet, source.FilterControls, () => XlsbWorksheetMarkup.Append(worksheet, "extLst"));
    }

    private void ProjectFilterControls(ExcelPartRef owner, OfficeXmlNode root, IReadOnlyCollection<XlsbFilterControlPart> controls, Func<OfficeXmlNode> addExtensionList) {
        foreach (var group in controls.GroupBy(static control => control.Kind)) {
            group.Key.WriteMarkup(root, group.Select(control => {
                ExcelPartRef part = owner.AddNewPart(control.Kind.Part);
                part.Feed(control.Definition);
                _workbook.ProjectionPartUris[control.PartName] = part.Name;
                return owner.GetIdOfPart(part)!;
            }).ToArray(), addExtensionList);
        }
    }

    internal void ProjectPeople() {
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        foreach ((_, string partName) in _workbook.PersonParts) Copy(workbook, partName, Write.XlsbThreadedCommentParts.PersonRelationshipType, null);
    }

    /// <summary>Copies the parts with pictures in cells and linked data types, and the cell metadata that names them.</summary>
    internal void ProjectRichValues() {
        if (_workbook.CarriedRichValues is not { } values) return;
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        foreach ((_, string type, string partName) in _workbook.RichValueParts) Copy(workbook, partName, type, null);
        if (values.Count == 0) return;
        ExcelPartRef metadata = _document.GetOrCreateCellMetadataPart();
        ExcelSheet.AddImportedValueBlocks(metadata.Root, values);
        metadata.SaveRoot();
    }

    /// <summary>Copies a worksheet-related native part and its own part graph under <paramref name="id"/>.</summary>
    internal void ProjectWorksheetPart(ExcelPartRef owner, string sourceName, string relationshipType, string id) =>
        Copy(owner, sourceName, relationshipType, id);

    private ExcelPartRef Copy(ExcelPartRef owner, string sourceName, string relationshipType, string? id) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (_copied.TryGetValue(sourceName, out var existing)) {
            if (existing.RelationshipType != relationshipType) throw new NotSupportedException("One related part cannot be projected through conflicting relationship types.");
            return owner.AddRelatedPart(existing, id);
        }
        XlsbProjectedPart source = _workbook.RelatedParts[sourceName];
        ExcelPartRef target = CreatePart(owner, relationshipType, source.ContentType, id, Path.GetExtension(sourceName));
        _copied.Add(sourceName, target);
        _workbook.ProjectionPartUris[sourceName] = target.Name;
        target.Feed(source.ProjectedBytes ?? source.Bytes);
        CopyRelationships(target, sourceName);
        return target;
    }

    private void CopyRelationships(ExcelPartRef owner, string sourceName) {
        foreach (var relationship in _workbook.RelatedParts[sourceName].Relationships.Values) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (relationship.IsExternal) {
                var target = OfficeIMO.Excel.OpenXml.ExcelPartRef.ToUri(relationship.Target);
                if (relationship.Type == OfficeRelationships + "hyperlink") owner.AddExternalHyperlink(target, relationship.Id);
                else owner.AddExternalReference(relationship.Type, target, relationship.Id);
            } else if (!relationship.IsPart) {
                owner.AddHyperlink(ExcelPartRef.ToUri(relationship.Target), isExternal: false, relationship.Id);
            } else Copy(owner, XlsbPackagePartReader.ResolveTarget(sourceName, relationship.Target), relationship.Type, relationship.Id);
        }
    }

    private static ExcelPartRef CreatePart(ExcelPartRef owner, string type, string contentType, string? id, string extension) {
        if (type == OfficeRelationships + "drawing" && contentType == "application/vnd.openxmlformats-officedocument.drawing+xml") return owner.AddNewPart(ExcelPartKind.Drawings, id);
        if (type == OfficeRelationships + "chart" && contentType == "application/vnd.openxmlformats-officedocument.drawingml.chart+xml") return owner.AddNewPart(ExcelPartKind.Chart, id);
        if (type == OfficeRelationships + "chartUserShapes" && contentType == "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml") return owner.AddNewPart(ExcelPartKind.ChartDrawing, id);
        if (type == OfficeRelationships + "vmlDrawing" && contentType == "application/vnd.openxmlformats-officedocument.vmlDrawing") return owner.AddNewPart(ExcelPartKind.VmlDrawing, id);
        if (type == ExcelPackagePartTypes.RelationshipTypeOf(ExcelPartKind.ExtendedChart) && contentType == "application/vnd.ms-office.chartex+xml") return owner.AddNewPart(ExcelPartKind.ExtendedChart, id);
        if (type == Write.XlsbWorksheetPrinterSettings.RelationshipType && contentType == Write.XlsbWorksheetPrinterSettings.ContentType) return owner.AddNewPart(ExcelPartKind.PrinterSettings, id);
        if (type == "http://schemas.microsoft.com/office/2011/relationships/chartStyle" && contentType == "application/vnd.ms-office.chartstyle+xml") return owner.AddNewPart(ExcelPartKind.ChartStyle, id);
        if (type == "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" && contentType == "application/vnd.ms-office.chartcolorstyle+xml") return owner.AddNewPart(ExcelPartKind.ChartColorStyle, id);
        if (type == OfficeRelationships + "themeOverride" && contentType == "application/vnd.openxmlformats-officedocument.themeOverride+xml") return owner.AddNewPart(ExcelPartKind.ThemeOverride, id);
        if (type == Write.XlsbThreadedCommentParts.CommentRelationshipType && contentType == Write.XlsbThreadedCommentParts.CommentContentType) return owner.AddNewPart(ExcelPartKind.ThreadedComments, id);
        if (type == Write.XlsbThreadedCommentParts.PersonRelationshipType && contentType == Write.XlsbThreadedCommentParts.PersonContentType) return owner.AddNewPart(ExcelPartKind.WorkbookPeople, id);
        if (type == RichValueParts.Values) return owner.AddNewPart(ExcelPartKind.RichValues, id);
        if (type == RichValueParts.Structures) return owner.AddNewPart(ExcelPartKind.RichValueStructures, id);
        if (type == OfficeRelationships + "image") return owner.AddBinaryPart(ExcelPartKind.Image, contentType, id!);
        if (type == OfficeRelationships + "package") return owner.AddBinaryPart(ExcelPartKind.EmbeddedPackage, contentType, id!);
        return owner.AddExtendedPart(type, contentType, string.IsNullOrEmpty(extension) ? ".bin" : extension, id);
    }
}

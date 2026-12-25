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
        string id = source.DrawingRelationshipId!;
        var drawing = source.Relationships[id];
        Copy(part, XlsbPackagePartReader.ResolveTarget(source.PartName!, drawing.Target), drawing.Type, id);
        OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), spreadsheet, "chartsheet");
        var chartsheet = new OfficeXmlNode(tree, tree.Root);
        XlsbOwnedWorksheetMarkup.WriteChartSheetMarkup(chartsheet, source.ChartCodeName, tabSelected: false, id);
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
    /// Records which document parts hold the native worksheet drawing graphs of <paramref name="workbook"/>, matching
    /// the graphs by relationship id. A newly written package copies the document's drawing relationships verbatim.
    /// </summary>
    internal static void MapWorksheetDrawings(ExcelDocument document, XlsbWorkbook workbook) {
        foreach (XlsbSheet source in workbook.Worksheets) {
            if (source.DrawingPartName == null) continue;
            ExcelSheet? sheet = document.Sheets.FirstOrDefault(item => item.Name == source.Name);
            if (sheet == null) continue;
            OfficeXmlNode drawing = sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "drawing");
            if (drawing.Attribute(OfficeXmlNamespaces.Relationships, "id") is not string id) continue;
            ExcelPartRef part = ExcelPartRef.Worksheet(sheet).GetPartById(id);
            if (part.Kind != ExcelPartKind.Drawings) continue;
            MapGraph(workbook, source.DrawingPartName, part, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        }
    }

    private static void MapGraph(XlsbWorkbook workbook, string sourceName, ExcelPartRef part, HashSet<string> visited) {
        if (!visited.Add(sourceName) || !workbook.RelatedParts.TryGetValue(sourceName, out var source)) return;
        workbook.ProjectionPartUris[sourceName] = part.Name;
        foreach (var relationship in source.Relationships.Values) {
            if (relationship.IsExternal) continue;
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

    internal void ProjectPeople() {
        ExcelPartRef workbook = ExcelPartRef.Workbook(_document);
        foreach ((_, string partName) in _workbook.PersonParts) Copy(workbook, partName, Write.XlsbThreadedCommentParts.PersonRelationshipType, null);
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
        target.Feed(source.Bytes);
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
            } else Copy(owner, XlsbPackagePartReader.ResolveTarget(sourceName, relationship.Target), relationship.Type, relationship.Id);
        }
    }

    private static ExcelPartRef CreatePart(ExcelPartRef owner, string type, string contentType, string? id, string extension) {
        if (type == OfficeRelationships + "drawing" && contentType == "application/vnd.openxmlformats-officedocument.drawing+xml") return owner.AddNewPart(ExcelPartKind.Drawings, id);
        if (type == OfficeRelationships + "chart" && contentType == "application/vnd.openxmlformats-officedocument.drawingml.chart+xml") return owner.AddNewPart(ExcelPartKind.Chart, id);
        if (type == OfficeRelationships + "chartUserShapes" && contentType == "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml") return owner.AddNewPart(ExcelPartKind.ChartDrawing, id);
        if (type == OfficeRelationships + "vmlDrawing" && contentType == "application/vnd.openxmlformats-officedocument.vmlDrawing") return owner.AddNewPart(ExcelPartKind.VmlDrawing, id);
        if (type == "http://schemas.microsoft.com/office/2011/relationships/chartStyle" && contentType == "application/vnd.ms-office.chartstyle+xml") return owner.AddNewPart(ExcelPartKind.ChartStyle, id);
        if (type == "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" && contentType == "application/vnd.ms-office.chartcolorstyle+xml") return owner.AddNewPart(ExcelPartKind.ChartColorStyle, id);
        if (type == OfficeRelationships + "themeOverride" && contentType == "application/vnd.openxmlformats-officedocument.themeOverride+xml") return owner.AddNewPart(ExcelPartKind.ThemeOverride, id);
        if (type == Write.XlsbThreadedCommentParts.CommentRelationshipType && contentType == Write.XlsbThreadedCommentParts.CommentContentType) return owner.AddNewPart(ExcelPartKind.ThreadedComments, id);
        if (type == Write.XlsbThreadedCommentParts.PersonRelationshipType && contentType == Write.XlsbThreadedCommentParts.PersonContentType) return owner.AddNewPart(ExcelPartKind.WorkbookPeople, id);
        if (type == OfficeRelationships + "image") return owner.AddBinaryPart(ExcelPartKind.Image, contentType, id!);
        if (type == OfficeRelationships + "package") return owner.AddBinaryPart(ExcelPartKind.EmbeddedPackage, contentType, id!);
        return owner.AddExtendedPart(type, contentType, string.IsNullOrEmpty(extension) ? ".bin" : extension, id);
    }
}

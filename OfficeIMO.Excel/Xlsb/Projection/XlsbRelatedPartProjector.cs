using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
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
    private readonly Dictionary<string, OpenXmlPart> _copied = new(StringComparer.OrdinalIgnoreCase);

    internal XlsbRelatedPartProjector(ExcelDocument document, XlsbWorkbook workbook, System.Threading.CancellationToken cancellationToken) {
        _document = document; _workbook = workbook; _cancellationToken = cancellationToken;
    }

    internal void ProjectChartSheet(XlsbSheet source) {
        WorkbookPart workbook = _document.WorkbookPartRoot;
        var part = workbook.AddNewPart<ChartsheetPart>();
        part.Chartsheet = new Chartsheet();
        if (!string.IsNullOrEmpty(source.ChartCodeName)) part.Chartsheet.Append(new ChartSheetProperties { CodeName = source.ChartCodeName });
        part.Chartsheet.Append(new ChartSheetViews(new ChartSheetView { WorkbookViewId = 0 }));
        string id = source.DrawingRelationshipId!;
        var drawing = source.Relationships[id];
        Copy(part, XlsbPackagePartReader.ResolveTarget(source.PartName!, drawing.Target), drawing.Type, id);
        part.Chartsheet.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = id });
        part.Chartsheet.Save();
        var sheets = _document.WorkbookRoot.Sheets ?? _document.WorkbookRoot.AppendChild(new Sheets());
        uint nextId = sheets.Elements<Sheet>().Select(item => item.SheetId?.Value ?? 0).DefaultIfEmpty().Max() + 1;
        sheets.Append(new Sheet {
            Id = workbook.GetIdOfPart(part), SheetId = nextId, Name = source.Name,
            State = source.State == 1 ? SheetStateValues.Hidden : source.State == 2 ? SheetStateValues.VeryHidden : (SheetStateValues?)null
        });
    }

    /// <summary>Projects a worksheet's drawing graph under the same relationship id the native BrtDrawing uses.</summary>
    internal void ProjectWorksheetDrawing(ExcelSheet target, XlsbSheet source) {
        if (source.DrawingPartName == null || source.DrawingRelationshipId == null) return;
        var relationship = source.Relationships[source.DrawingRelationshipId];
        Copy(target.WorksheetPart, source.DrawingPartName, relationship.Type, source.DrawingRelationshipId);
        var worksheet = target.WorksheetPart.Worksheet ?? throw new InvalidDataException($"Worksheet '{target.Name}' has no worksheet root.");
        worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = source.DrawingRelationshipId });
    }

    /// <summary>
    /// Records which document parts hold the native worksheet drawing graphs of <paramref name="workbook"/>, matching
    /// the graphs by relationship id. A newly written package copies the document's drawing relationships verbatim.
    /// </summary>
    internal static void MapWorksheetDrawings(ExcelDocument document, XlsbWorkbook workbook) {
        foreach (XlsbSheet source in workbook.Worksheets) {
            if (source.DrawingPartName == null) continue;
            ExcelSheet? sheet = document.Sheets.FirstOrDefault(item => item.Name == source.Name);
            var drawing = sheet?.WorksheetPart.Worksheet?.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Drawing>();
            if (drawing?.Id?.Value is not string id || sheet!.WorksheetPart.GetPartById(id) is not DrawingsPart part) continue;
            MapGraph(workbook, source.DrawingPartName, part, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        }
    }

    private static void MapGraph(XlsbWorkbook workbook, string sourceName, OpenXmlPart part, HashSet<string> visited) {
        if (!visited.Add(sourceName) || !workbook.RelatedParts.TryGetValue(sourceName, out var source)) return;
        workbook.ProjectionPartUris[sourceName] = part.Uri.OriginalString;
        foreach (var relationship in source.Relationships.Values) {
            if (relationship.IsExternal) continue;
            foreach (var child in part.Parts) {
                if (child.RelationshipId != relationship.Id) continue;
                MapGraph(workbook, XlsbPackagePartReader.ResolveTarget(sourceName, relationship.Target), child.OpenXmlPart, visited);
            }
        }
    }

    internal void ProjectTheme() {
        if (_workbook.ThemePartName == null) return;
        string sourceName = _workbook.ThemePartName;
        WorkbookPart workbook = _document.WorkbookPartRoot;
        if (workbook.ThemePart != null) workbook.DeletePart(workbook.ThemePart);
        ThemePart part = workbook.AddNewPart<ThemePart>();
        using (var input = new MemoryStream(_workbook.RelatedParts[sourceName].Bytes, writable: false)) part.FeedData(input);
        _copied.Add(sourceName, part);
        _workbook.ProjectionPartUris[sourceName] = part.Uri.OriginalString;
        CopyRelationships(part, sourceName);
    }

    internal void ProjectVba() {
        if (!string.IsNullOrEmpty(_workbook.CodeName)) {
            var properties = _document.WorkbookRoot.GetFirstChild<WorkbookProperties>();
            if (properties == null) { properties = new WorkbookProperties(); _document.WorkbookRoot.AddChild(properties, true); }
            properties.CodeName = _workbook.CodeName;
        }
        if (_workbook.VbaProjectPartName == null) return;
        string sourceName = _workbook.VbaProjectPartName;
        _document.AddMacro(_workbook.RelatedParts[sourceName].Bytes);
        var part = _document.WorkbookPartRoot.VbaProjectPart!;
        _copied.Add(sourceName, part);
        _workbook.ProjectionPartUris[sourceName] = part.Uri.OriginalString;
        CopyRelationships(part, sourceName);
    }

    /// <summary>Copies a worksheet-related native part and its own part graph under <paramref name="id"/>.</summary>
    internal void ProjectWorksheetPart(ExcelPartRef owner, string sourceName, string relationshipType, string id) =>
        Copy((WorksheetPart)owner.SdkPart!, sourceName, relationshipType, id);

    private OpenXmlPart Copy(OpenXmlPartContainer owner, string sourceName, string relationshipType, string id) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (_copied.TryGetValue(sourceName, out var existing)) {
            if (existing.RelationshipType != relationshipType) throw new NotSupportedException("One related part cannot be projected through conflicting relationship types.");
            return owner.AddPart(existing, id);
        }
        XlsbProjectedPart source = _workbook.RelatedParts[sourceName];
        OpenXmlPart target = CreatePart(owner, relationshipType, source.ContentType, id, Path.GetExtension(sourceName));
        _copied.Add(sourceName, target);
        _workbook.ProjectionPartUris[sourceName] = target.Uri.OriginalString;
        using (var input = new MemoryStream(source.Bytes, writable: false)) target.FeedData(input);
        CopyRelationships(target, sourceName);
        return target;
    }

    private void CopyRelationships(OpenXmlPart owner, string sourceName) {
        foreach (var relationship in _workbook.RelatedParts[sourceName].Relationships.Values) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (relationship.IsExternal) {
                var target = new Uri(relationship.Target, UriKind.RelativeOrAbsolute);
                if (relationship.Type == OfficeRelationships + "hyperlink") owner.AddHyperlinkRelationship(target, true, relationship.Id);
                else owner.AddExternalRelationship(relationship.Type, target, relationship.Id);
            } else Copy(owner, XlsbPackagePartReader.ResolveTarget(sourceName, relationship.Target), relationship.Type, relationship.Id);
        }
    }

    private static OpenXmlPart CreatePart(OpenXmlPartContainer owner, string type, string contentType, string id, string extension) {
        if (type == OfficeRelationships + "drawing" && contentType == "application/vnd.openxmlformats-officedocument.drawing+xml") return owner.AddNewPart<DrawingsPart>(id);
        if (type == OfficeRelationships + "chart" && contentType == "application/vnd.openxmlformats-officedocument.drawingml.chart+xml") return owner.AddNewPart<ChartPart>(id);
        if (type == OfficeRelationships + "chartUserShapes" && contentType == "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml") return owner.AddNewPart<ChartDrawingPart>(id);
        if (type == OfficeRelationships + "vmlDrawing" && contentType == "application/vnd.openxmlformats-officedocument.vmlDrawing") return owner.AddNewPart<VmlDrawingPart>(id);
        if (type == "http://schemas.microsoft.com/office/2011/relationships/chartStyle" && contentType == "application/vnd.ms-office.chartstyle+xml") return owner.AddNewPart<ChartStylePart>(id);
        if (type == "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" && contentType == "application/vnd.ms-office.chartcolorstyle+xml") return owner.AddNewPart<ChartColorStylePart>(id);
        if (type == OfficeRelationships + "themeOverride" && contentType == "application/vnd.openxmlformats-officedocument.themeOverride+xml") return owner.AddNewPart<ThemeOverridePart>(id);
        if (type == OfficeRelationships + "image") return owner.AddNewPart<ImagePart>(contentType, id);
        if (type == OfficeRelationships + "package") return owner.AddNewPart<EmbeddedPackagePart>(contentType, id);
        return owner.AddExtendedPart(type, contentType, string.IsNullOrEmpty(extension) ? ".bin" : extension, id);
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb;

internal static partial class XlsbWorkbookReader {
    private static readonly HashSet<string> TimelineContentTypes = new(StringComparer.OrdinalIgnoreCase) {
        "application/vnd.ms-excel.timelineCache+xml", "application/vnd.ms-excel.timeline+xml"
    };

    /// <summary>
    /// Decodes the slicers and timelines of the workbook. They depend on each other through their caches, so all of them stay
    /// in their native parts when one can't be decoded, such as a slicer of an OLAP cube.
    /// </summary>
    private static void ReadFilterControls(XlsbPackagePartReader parts, string workbookPartName, IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
        XlsbImportOptions options, XlsbWorkbook workbook, XlsbRecordReadBudget recordBudget) {
        if (!relationships.Values.Concat(workbook.Worksheets.SelectMany(static sheet => sheet.Relationships.Values)).Any(static item => XlsbFilterControlKind.IsRelationshipType(item.Type))
            && workbook.FilterControlIds.Count == 0 && workbook.Worksheets.All(static sheet => sheet.FilterControlIds.Count == 0)) return;
        string current = workbookPartName;
        try {
            var related = new List<(string Name, byte[] Bytes)>();
            var skipped = new List<(string Name, int Count)>();
            var caches = new Dictionary<string, XlsbFilterControlKind>(StringComparer.OrdinalIgnoreCase);
            foreach ((XlsbFilterControlPart part, OfficeXmlNode root) in Decode(workbookPartName, relationships, workbook.FilterControlIds)) {
                current = part.PartName;
                RequireTargets(root, workbook);
                caches.Add(XlsbFilterControlMarkup.Text(root, "name") ?? string.Empty, part.Kind);
                workbook.FilterControls.Add(part with { Definition = root.OuterXml() });
            }
            foreach (XlsbSheet sheet in workbook.Worksheets) {
                foreach ((XlsbFilterControlPart part, OfficeXmlNode root) in Decode(sheet.PartName!, sheet.Relationships, sheet.FilterControlIds)) {
                    current = part.PartName;
                    foreach (OfficeXmlNode control in root.Children()) {
                        if (!caches.TryGetValue(XlsbFilterControlMarkup.Text(control, "cache") ?? string.Empty, out XlsbFilterControlKind? cache) || cache.IsTimeline != part.Kind.IsTimeline) {
                            throw new InvalidDataException("a slicer or timeline has no cache.");
                        }
                    }
                    sheet.FilterControls.Add(part);
                }
            }
            foreach ((string name, byte[] bytes) in related) AddRelatedPart(parts, workbook, name, bytes, new Dictionary<string, XlsbPackageRelationship>(), options);
            foreach ((string name, int count) in skipped) ReportSkippedPivotContent(workbook, name, count);
            return;

            List<(XlsbFilterControlPart Part, OfficeXmlNode Root)> Decode(string owner, IReadOnlyDictionary<string, XlsbPackageRelationship> links, List<(XlsbFilterControlKind Kind, string RelationshipId)> ids) {
                if (links.Values.Count(static item => XlsbFilterControlKind.IsRelationshipType(item.Type)) != ids.Count) throw new InvalidDataException("the file doesn't list all of its slicers and timelines.");
                return ids.Select(item => {
                    current = owner;
                    if (!links.TryGetValue(item.RelationshipId, out XlsbPackageRelationship? link) || link.IsExternal || !XlsbFilterControlKind.IsRelationshipType(link.Type)) {
                        throw new InvalidDataException($"the relationship '{item.RelationshipId}' is missing or of another type.");
                    }
                    current = XlsbPackagePartReader.ResolveTarget(owner, link.Target);
                    if (related.Exists(part => part.Name == current)) throw new InvalidDataException("the part is used twice.");
                    if (parts.ReadRelationships(current, options.CancellationToken).Count != 0) throw new InvalidDataException("it has related parts.");
                    byte[] native = parts.ReadPart(current, options.CancellationToken);
                    string contentType = parts.GetContentType(current);
                    if (item.Kind.IsTimeline ? !TimelineContentTypes.Contains(contentType) : contentType != item.Kind.ContentType) throw new InvalidDataException($"it has the type '{contentType}'.");
                    OfficeXmlNode root;
                    int count = 0;
                    if (item.Kind.IsTimeline) root = XlsbWorksheetMarkup.Parse(native);
                    else if (item.Kind.Part == ExcelPartKind.SlicerCache) root = XlsbSlicerCodec.ReadCache(ReadRecords(native, options, recordBudget), options, out count);
                    else root = XlsbSlicerCodec.ReadSlicers(ReadRecords(native, options, recordBudget), options, out count);
                    related.Add((current, native));
                    if (count != 0) skipped.Add((current, count));
                    return (new XlsbFilterControlPart(item.Kind, item.RelationshipId, current, item.Kind.IsTimeline ? native : root.OuterXml()), root);
                }).ToList();
            }
        } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException or ArgumentException or System.Xml.XmlException) {
            workbook.HasUndecodedFilterControls = true;
            workbook.FilterControls.Clear();
            foreach (XlsbSheet sheet in workbook.Worksheets) sheet.FilterControls.Clear();
            workbook.AddDiagnostic(new XlsbImportDiagnostic("xlsb-filter-controls-preserved", OfficeDiagnosticSeverity.Warning,
                $"Kept the slicers and timelines native because part '{current}' could not be decoded: {exception.Message}", current));
        }
        RemoveUnknownFrames(workbook);
    }

    // Tabs have numbers of their own in the file. The projection counts them.
    private static void RequireTargets(OfficeXmlNode cache, XlsbWorkbook workbook) {
        int before = 0;
        int left = XlsbFilterControlMarkup.MapPivotTables(cache, (tab, name) => {
            before++;
            int index = workbook.Sheets.ToList().FindIndex(sheet => sheet.TabId == tab);
            return index >= 0 && workbook.Sheets[index].PivotTables.Exists(table => string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase)) ? (uint)index + 1U : null;
        });
        if (left != before) throw new InvalidDataException("one of its pivot tables is missing or could not be decoded.");
        if (XlsbFilterControlMarkup.TableColumn(cache) is { } target) {
            if (!workbook.Tables.TryGetValue(target.Table, out XlsbTable? table) || !table.IsProjected || !HasColumn(table.Definition, target.Column)) throw new InvalidDataException("its table is missing or could not be decoded.");
        } else if (left == 0) {
            throw new InvalidDataException("it filters nothing that could be decoded.");
        }
    }

    private static bool HasColumn(OfficeXmlNode table, uint column) => table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns")
        .Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn").ToList().Any(item => item.UInt32Attribute("id") == column);

    // A drawing that shows a slicer the projected workbook doesn't have would make Excel repair that workbook.
    private static void RemoveUnknownFrames(XlsbWorkbook workbook) {
        foreach (string? name in workbook.Sheets.Select(static sheet => sheet.DrawingPartName)) {
            if (name != null && workbook.RelatedParts.TryGetValue(name, out XlsbProjectedPart? drawing)) drawing.ProjectedBytes = XlsbFilterControlMarkup.RemoveFrames(drawing.Bytes, static (_, _) => false);
        }
    }
}

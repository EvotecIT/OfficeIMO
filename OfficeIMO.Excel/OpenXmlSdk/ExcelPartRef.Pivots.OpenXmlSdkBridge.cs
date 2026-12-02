using DocumentFormat.OpenXml.Packaging;

namespace OfficeIMO.Excel.OpenXml;

internal readonly partial struct ExcelPartRef {
    internal T? ReadPivotXml<T>(bool cacheLoad = true) where T : PivotXml.Element, new() =>
        _part == null ? null : ExcelPivotParts.Read<T>(_part, cacheLoad);

    internal void WritePivotXml(PivotXml.Element root) => _part!.WritePivotXml(root);

    internal Stream OpenPivotRecordsForWrite() => ((PivotTableCacheRecordsPart)_part!).OpenPivotRecordsForWrite();

    internal void DeleteExternalRelationshipIfPresent(string id) {
        if (_part == null) return;
        foreach (var relationship in _part.ExternalRelationships) {
            if (!string.Equals(relationship.Id, id, StringComparison.Ordinal)) continue;
            _part.DeleteExternalRelationship(relationship);
            return;
        }
    }
}

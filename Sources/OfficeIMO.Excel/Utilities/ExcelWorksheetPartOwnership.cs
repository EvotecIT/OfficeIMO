using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Tracks worksheet-owned package descendants so deleting one sheet cannot remove a shared graph.</summary>
internal static class ExcelWorksheetPartOwnership {
    internal static Dictionary<string, HashSet<string>> Capture(ExcelDocument document) {
        var result = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        foreach (ExcelSheet sheet in document.Sheets) {
            ExcelPartRef worksheet = ExcelPartRef.Worksheet(sheet);
            var visited = new HashSet<ExcelPartRef> { worksheet };
            var queue = new Queue<ExcelPartRef>();
            queue.Enqueue(worksheet);
            while (queue.Count > 0) {
                ExcelPartRef part = queue.Dequeue();
                if (!result.TryGetValue(part.Name, out var owners)) {
                    owners = new HashSet<string>(StringComparer.Ordinal);
                    result.Add(part.Name, owners);
                }
                owners.Add(worksheet.Name);
                foreach (var (_, child) in part.Parts) {
                    if (visited.Add(child)) queue.Enqueue(child);
                }
            }
        }
        return result;
    }
}

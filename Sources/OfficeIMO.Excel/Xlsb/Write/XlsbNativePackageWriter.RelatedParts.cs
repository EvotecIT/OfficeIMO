using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Model;
using System.Xml;
using System.Xml.Linq;
using System.IO.Compression;

namespace OfficeIMO.Excel.Xlsb.Write;

internal static partial class XlsbNativePackageWriter {
    private static void RebindTableFormulas(ZipArchive archive, XlsbSheetStructure structure, IDictionary<string, byte[]> replacements, ISet<string> deletions,
        ISet<string> generated, int maximumPartBytes, long maximumBytes) {
        if (!structure.References.HasMoves) return;
        using var stream = (FindEntry(archive, "[Content_Types].xml") ?? throw new InvalidDataException("Missing native XLSB content types.")).Open();
        var types = XDocument.Load(stream);
        foreach (var type in types.Root!.Elements().Where(element => (string?)element.Attribute("ContentType") == "application/vnd.ms-excel.table")) {
            string name = ((string?)type.Attribute("PartName") ?? throw new InvalidDataException("A native table part has no package name.")).TrimStart('/');
            // Re-encoded tables already use the current positions.
            if (deletions.Contains(name) || generated.Contains(name)) continue;
            byte[] bytes = replacements.TryGetValue(name, out byte[]? replacement) ? replacement
                : ReadEntry(FindEntry(archive, name) ?? throw new InvalidDataException("Missing native XLSB table part."), maximumPartBytes);
            replacements[name] = XlsbFormulaRecordRebinder.RebindPart(bytes, structure.References, maximumBytes);
        }
    }

    private static void CopyRenamedRelatedParts(ExcelDocument document, XlsbWorkbook source, IDictionary<string, byte[]> replacements) {
        var renames = document.NativeXlsbPreservation.ReverseRenames(document);
        if (renames.Count == 0) return;
        var parts = new Dictionary<string, ExcelPartRef>(StringComparer.Ordinal);
        var queue = new Queue<ExcelPartRef>(document.ReadPackageRootParts());
        while (queue.Count > 0) {
            ExcelPartRef part = queue.Dequeue();
            if (parts.ContainsKey(part.Name)) continue;
            parts.Add(part.Name, part);
            foreach ((_, ExcelPartRef child) in part.Parts) queue.Enqueue(child);
        }
        foreach (var mapping in source.ProjectionPartUris) {
            if (!parts.TryGetValue(mapping.Value, out ExcelPartRef part)) continue;
            // These are written from their records instead.
            if (part.Kind is ExcelPartKind.ExternalWorkbook or ExcelPartKind.Pivot or ExcelPartKind.PivotCacheDefinition or ExcelPartKind.PivotCacheRecords
                or ExcelPartKind.SlicerCache or ExcelPartKind.TimelineCache or ExcelPartKind.Slicers or ExcelPartKind.Timeline) continue;
            OfficeXmlNode root = part.Root;
            if (root.IsNone) continue;
            byte[] markup = root.OuterXmlPreservingMarkup();
            if (markup.SequenceEqual(ExcelPackageReferenceNormalizer.Copy(root, renames).OuterXmlPreservingMarkup())) continue;
            using var output = new MemoryStream();
            using (var writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false) })) {
                writer.WriteStartDocument();
                writer.WriteRaw(Encoding.UTF8.GetString(markup));
            }
            replacements[mapping.Key] = output.ToArray();
        }
    }
}

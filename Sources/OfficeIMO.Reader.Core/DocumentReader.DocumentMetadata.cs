using System.Globalization;

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    private static IReadOnlyList<OfficeDocumentMetadataEntry> BuildChunkDocumentMetadata(
        ReaderInputKind kind,
        IReadOnlyList<ReaderChunk> chunks,
        IReadOnlyList<OfficeDocumentBlock> blocks,
        IReadOnlyList<ReaderTable> tables,
        IReadOnlyList<ReaderVisual> visuals,
        IReadOnlyList<OfficeDocumentPage> pages,
        IReadOnlyList<OfficeDocumentAsset> assets) {
        var entries = new List<OfficeDocumentMetadataEntry>();
        if (kind == ReaderInputKind.Project) {
            var summary = tables.FirstOrDefault(t => t.Kind == "project-project");
            if (summary != null && summary.Rows.Count == 1) {
                var values = summary.Rows[0];
                for (int i = 0; i < Math.Min(summary.Columns.Count, values.Count); i++) {
                    string key = summary.Columns[i];
                    if (key is not ("Format" or "ProducerVersion" or "EditProfile") || string.IsNullOrWhiteSpace(values[i])) continue;
                    entries.Add(new OfficeDocumentMetadataEntry {
                        Id = "reader-project-" + key.ToLowerInvariant(), Category = "reader.container",
                        Name = key, Value = values[i], ValueType = "string"
                    });
                }
            }
        }
        AddCountMetadata(entries, "reader-chunk-count", "reader.summary", "ChunkCount", chunks.Count);
        AddCountMetadata(entries, "reader-block-count", "reader.summary", "BlockCount", blocks.Count);
        AddCountMetadata(entries, "reader-table-count", "reader.summary", "TableCount", tables.Count);
        AddCountMetadata(entries, "reader-visual-count", "reader.summary", "VisualCount", visuals.Count);
        AddCountMetadata(entries, "reader-asset-count", "reader.summary", "AssetCount", assets.Count);

        if (kind == ReaderInputKind.Excel) {
            AddCountMetadata(entries, "reader-sheet-count", "reader.container", "SheetCount", pages.Count(static page => string.Equals(page.Location.SourceBlockKind, "sheet", StringComparison.Ordinal)));
        } else if (kind == ReaderInputKind.PowerPoint) {
            AddCountMetadata(entries, "reader-slide-count", "reader.container", "SlideCount", pages.Count(static page => string.Equals(page.Location.SourceBlockKind, "slide", StringComparison.Ordinal)));
        } else if (kind == ReaderInputKind.Pdf) {
            AddCountMetadata(entries, "reader-page-count", "reader.container", "PageCount", pages.Count(static page => string.Equals(page.Location.SourceBlockKind, "page", StringComparison.Ordinal)));
        } else if (kind == ReaderInputKind.Xps) {
            AddCountMetadata(entries, "reader-page-count", "reader.container", "PageCount", pages.Count(static page => string.Equals(page.Location.SourceBlockKind, "fixed-page", StringComparison.Ordinal)));
        }

        return entries.Count == 0 ? Array.Empty<OfficeDocumentMetadataEntry>() : entries.AsReadOnly();
    }

    private static void AddCountMetadata(List<OfficeDocumentMetadataEntry> entries, string id, string category, string name, int count) {
        if (count == 0) {
            return;
        }

        entries.Add(new OfficeDocumentMetadataEntry {
            Id = id,
            Category = category,
            Name = name,
            Value = count.ToString(CultureInfo.InvariantCulture),
            ValueType = "count"
        });
    }
}

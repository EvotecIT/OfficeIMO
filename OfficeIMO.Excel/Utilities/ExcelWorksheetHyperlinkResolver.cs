using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal static partial class ExcelWorksheetHyperlinkResolver {
        internal static Dictionary<string, ExcelHyperlinkInfo> BuildMap(object worksheetPart, string? boundsRangeA1) {
            if (!string.IsNullOrWhiteSpace(boundsRangeA1) &&
                ExcelA1.TryParseRange(boundsRangeA1!, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return BuildMap(worksheetPart, firstRow, firstColumn, lastRow, lastColumn);
            }
            return BuildMap(worksheetPart, 1, 1, ExcelA1.MaxRows, ExcelA1.MaxColumns);
        }

        internal static Dictionary<string, ExcelHyperlinkInfo> BuildMap(object worksheetPart,
            int firstBoundRow, int firstBoundColumn, int lastBoundRow, int lastBoundColumn) {
            ArgumentNullException.ThrowIfNull(worksheetPart);
            return BuildMap(ExcelPartRef.FromSdk(worksheetPart), firstBoundRow, firstBoundColumn, lastBoundRow, lastBoundColumn);
        }

        private static Dictionary<string, ExcelHyperlinkInfo> BuildMap(ExcelPartRef part,
            int firstBoundRow, int firstBoundColumn, int lastBoundRow, int lastBoundColumn) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = part.Root;
            if (worksheet.IsNone) throw new InvalidOperationException("Worksheet is missing.");
            OfficeXmlNode hyperlinks = worksheet.Child(spreadsheet, "hyperlinks");
            var map = new Dictionary<string, ExcelHyperlinkInfo>(StringComparer.OrdinalIgnoreCase);
            if (hyperlinks.IsNone) return map;

            var targets = part.Hyperlinks().Where(relationship => !string.IsNullOrWhiteSpace(relationship.Id))
                .ToDictionary(relationship => relationship.Id, relationship => relationship.Target, StringComparer.OrdinalIgnoreCase);
            Uri? ResolveTarget(string id) => targets.TryGetValue(id, out Uri? uri) ? uri : null;
            foreach (OfficeXmlNode hyperlink in hyperlinks.Children(spreadsheet, "hyperlink")) {
                string? reference = hyperlink.Attribute("ref");
                if (string.IsNullOrWhiteSpace(reference)) continue;
                ExcelHyperlinkInfo? snapshot = CreateSnapshot(hyperlink, ResolveTarget);
                if (snapshot != null) AddReference(map, reference!, snapshot, firstBoundRow, firstBoundColumn, lastBoundRow, lastBoundColumn);
            }
            return map;
        }

        /// <summary>Resolves both the external source and its optional document bookmark for public metadata.</summary>
        internal static ExcelHyperlinkInfo? CreateSnapshot(OfficeXmlNode hyperlink, Func<string, Uri?> resolveTarget) {
            string? relationshipId = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id");
            Uri? resolved = !string.IsNullOrWhiteSpace(relationshipId) ? resolveTarget(relationshipId!) : null;
            bool isExternal = resolved != null;
            string? location = hyperlink.Attribute("location");
            string? target = isExternal ? ExternalTargetText(resolved) : location;
            if (isExternal && !string.IsNullOrEmpty(target) && !string.IsNullOrEmpty(location)) {
                int fragment = target!.IndexOf('#');
                if (fragment >= 0) target = target.Substring(0, fragment);
                target += "#" + location;
            }
            if (string.IsNullOrWhiteSpace(target)) return null;

            string? tooltip = hyperlink.Attribute("tooltip");
            return new ExcelHyperlinkInfo {
                IsExternal = isExternal,
                Target = target!,
                Tooltip = string.IsNullOrWhiteSpace(tooltip) ? null : tooltip,
            };
        }

        /// <summary>
        /// Returns the target text as the package stores it. A target that is not a valid URI reaches us as the Open XML
        /// SDK's placeholder URI subclass, whose text form is the stored target.
        /// </summary>
        private static string? ExternalTargetText(Uri? uri) =>
            uri == null ? null : uri.GetType() == typeof(Uri) ? uri.OriginalString : uri.ToString();

        private static void AddReference(
            Dictionary<string, ExcelHyperlinkInfo> map,
            string reference,
            ExcelHyperlinkInfo hyperlink,
            int firstBoundRow,
            int firstBoundColumn,
            int lastBoundRow,
            int lastBoundColumn) {
            string normalized = reference.Trim().Replace("$", string.Empty);
            if (ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                firstRow = Math.Max(firstRow, Math.Max(1, firstBoundRow));
                firstColumn = Math.Max(firstColumn, Math.Max(1, firstBoundColumn));
                lastRow = Math.Min(lastRow, Math.Min(ExcelA1.MaxRows, lastBoundRow));
                lastColumn = Math.Min(lastColumn, Math.Min(ExcelA1.MaxColumns, lastBoundColumn));
                if (firstRow > lastRow || firstColumn > lastColumn) {
                    return;
                }

                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        map[ExcelA1.CellReference(row, column)] = hyperlink;
                    }
                }

                return;
            }

            (int singleRow, int singleColumn) = ExcelA1.ParseCellRef(normalized);
            if (singleRow >= firstBoundRow &&
                singleRow <= lastBoundRow &&
                singleColumn >= firstBoundColumn &&
                singleColumn <= lastBoundColumn) {
                map[ExcelA1.CellReference(singleRow, singleColumn)] = hyperlink;
            }
        }
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal static partial class ExcelWorksheetHyperlinkResolver {
        internal static Dictionary<string, ExcelHyperlinkInfo> BuildMap(ExcelPartRef worksheetPart, string? boundsRangeA1) =>
            BuildMap(ReadLinks(worksheetPart), boundsRangeA1);

        internal static Dictionary<string, ExcelHyperlinkInfo> BuildMap(List<LinkedRange> links, string? boundsRangeA1) =>
            !string.IsNullOrWhiteSpace(boundsRangeA1) &&
                ExcelA1.TryParseRange(boundsRangeA1!, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                ? BuildMap(links, firstRow, firstColumn, lastRow, lastColumn)
                : BuildMap(links, 1, 1, ExcelA1.MaxRows, ExcelA1.MaxColumns);

        internal static Dictionary<string, ExcelHyperlinkInfo> BuildMap(ExcelPartRef part,
            int firstBoundRow, int firstBoundColumn, int lastBoundRow, int lastBoundColumn) =>
            BuildMap(ReadLinks(part), firstBoundRow, firstBoundColumn, lastBoundRow, lastBoundColumn);

        private static Dictionary<string, ExcelHyperlinkInfo> BuildMap(List<LinkedRange> links,
            int firstBoundRow, int firstBoundColumn, int lastBoundRow, int lastBoundColumn) {
            var map = new Dictionary<string, ExcelHyperlinkInfo>(StringComparer.OrdinalIgnoreCase);
            foreach (LinkedRange link in links) {
                int lastRow = Math.Min(link.LastRow, Math.Min(ExcelA1.MaxRows, lastBoundRow));
                int lastColumn = Math.Min(link.LastColumn, Math.Min(ExcelA1.MaxColumns, lastBoundColumn));
                for (int row = Math.Max(link.FirstRow, firstBoundRow); row <= lastRow; row++) {
                    for (int column = Math.Max(link.FirstColumn, firstBoundColumn); column <= lastColumn; column++) {
                        map[ExcelA1.CellReference(row, column)] = link.Hyperlink;
                    }
                }
            }
            return map;
        }

        /// <summary>Reads the links of a worksheet with the cells each one covers.</summary>
        internal static List<LinkedRange> ReadLinks(ExcelPartRef part) {
            OfficeXmlNode worksheet = part.Root;
            if (worksheet.IsNone) throw new InvalidOperationException("Worksheet is missing.");
            OfficeXmlNode hyperlinks = ExcelSheet.SelectedWorksheetMetadataChildren(worksheet, "hyperlinks").FirstOrDefault();
            var links = new List<LinkedRange>();
            if (hyperlinks.IsNone) return links;

            var targets = part.Hyperlinks().Where(relationship => !string.IsNullOrWhiteSpace(relationship.Id))
                .ToDictionary(relationship => relationship.Id, relationship => relationship.Target, StringComparer.OrdinalIgnoreCase);
            Uri? ResolveTarget(string id) => targets.TryGetValue(id, out Uri? uri) ? uri : null;
            foreach (OfficeXmlNode hyperlink in ExcelSheet.SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink")) {
                string? reference = hyperlink.Attribute("ref");
                if (string.IsNullOrWhiteSpace(reference)) continue;
                ExcelHyperlinkInfo? snapshot = CreateSnapshot(hyperlink, ResolveTarget);
                if (snapshot == null) continue;
                string normalized = reference!.Trim().Replace("$", string.Empty);
                if (!ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    (firstRow, firstColumn) = ExcelA1.ParseCellRef(normalized);
                    (lastRow, lastColumn) = (firstRow, firstColumn);
                }
                if (firstRow > 0 && firstColumn > 0) links.Add(new LinkedRange(firstRow, firstColumn, lastRow, lastColumn, snapshot));
            }
            return links;
        }

        internal readonly struct LinkedRange {
            internal LinkedRange(int firstRow, int firstColumn, int lastRow, int lastColumn, ExcelHyperlinkInfo hyperlink) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
                Hyperlink = hyperlink;
            }

            internal int FirstRow { get; }
            internal int FirstColumn { get; }
            internal int LastRow { get; }
            internal int LastColumn { get; }
            internal ExcelHyperlinkInfo Hyperlink { get; }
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
        /// Returns the target text as the package stores it. A target that is not a valid URI reaches us as the package's
        /// placeholder URI subclass, whose text form is the stored target.
        /// </summary>
        private static string? ExternalTargetText(Uri? uri) =>
            uri == null ? null : uri.GetType() == typeof(Uri) ? uri.OriginalString : uri.ToString();
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets worksheet merged ranges as reusable one-based A1 metadata.
        /// </summary>
        public IReadOnlyList<ExcelMergedRangeInfo> GetMergedRanges() => GetMergedRanges(int.MaxValue);

        /// <summary>
        /// Gets worksheet merged ranges while rejecting collections beyond the configured inspection limit.
        /// </summary>
        /// <param name="maxRanges">Maximum merge records inspected.</param>
        public IReadOnlyList<ExcelMergedRangeInfo> GetMergedRanges(int maxRanges) => GetMergedRanges(maxRanges, nameof(maxRanges));

        // limitName is the option of the calling converter that set maxRanges.
        internal IReadOnlyList<ExcelMergedRangeInfo> GetMergedRanges(int maxRanges, string limitName) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxRanges);
            return _excelDocument.ReadWorksheetGridMarkup(this, worksheet => ReadMergedRanges(worksheet, maxRanges, limitName));
        }

        /// <summary>Reads the merged ranges from the markup around the cells, which the Reader has loaded for the sheet's warnings.</summary>
        internal IReadOnlyList<ExcelMergedRangeInfo> GetViewMergedRanges() => _excelDocument.ExecuteReadWithoutMaterializing(() =>
            ReadMergedRanges(ViewWorksheetRoot, int.MaxValue, nameof(GetViewMergedRanges)));

        private static IReadOnlyList<ExcelMergedRangeInfo> ReadMergedRanges(OfficeXmlNode worksheet, int maximumRanges, string limitName) {
            var merges = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "mergeCells");
            if (merges.IsNone) {
                return Array.Empty<ExcelMergedRangeInfo>();
            }

            var ranges = new List<ExcelMergedRangeInfo>();
            int inspected = 0;
            foreach (OfficeXmlNode merge in merges.Children(OfficeXmlNamespaces.SpreadsheetML, "mergeCell")) {
                if (++inspected > maximumRanges) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, limitName, maximumRanges, message: "The merged-range count exceeds the configured inspection limit.");
                }
                string? reference = merge.Attribute("ref");
                if (string.IsNullOrWhiteSpace(reference)) {
                    continue;
                }

                string normalized = NormalizeMergeRangeReference(reference!);
                if (!ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    continue;
                }

                ranges.Add(new ExcelMergedRangeInfo {
                    A1Range = normalized,
                    StartRow = firstRow,
                    StartColumn = firstColumn,
                    EndRow = lastRow,
                    EndColumn = lastColumn
                });
            }

            return ranges.AsReadOnly();
        }

        private static string NormalizeMergeRangeReference(string reference) {
            int sheetSeparator = reference.LastIndexOf('!');
            string range = sheetSeparator >= 0 ? reference.Substring(sheetSeparator + 1) : reference;
            return range.Replace("$", string.Empty);
        }
    }
}

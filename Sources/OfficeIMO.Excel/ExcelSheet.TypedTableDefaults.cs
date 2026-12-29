using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    // Table authoring fits only its projected columns. Existing explicit widths are
    // intentional layout; auto-fit widths remain eligible for later table content.
    private void FinalizeTypedTable(ExcelTable table, OfficeTableOptions? options) {
        WriteLock(() => {
            if ((options as ExcelTableOptions)?.AutoFit != false && table.Range is { } range) {
                var (_, firstColumn, _, lastColumn) = ExcelA1.ParseRange(range);
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode definitions = WorksheetMetadataRoot.Child(spreadsheet, "cols");
                var explicitlySized = new bool[lastColumn - firstColumn + 1];
                foreach (OfficeXmlNode definition in definitions.Children(spreadsheet, "col")) {
                    if (ReadLayoutUInt32(definition, "min") is not uint min || ReadLayoutUInt32(definition, "max") is not uint max
                        || ReadLayoutDouble(definition, "width") == null || ReadLayoutBoolean(definition, "bestFit")
                        || IsDateWidthColumn(definition)) continue;
                    uint start = Math.Max(min, (uint)firstColumn);
                    uint end = Math.Min(max, (uint)lastColumn);
                    for (uint column = start; column <= end; column++) {
                        explicitlySized[column - (uint)firstColumn] = true;
                    }
                }
                int[] toFit = Enumerable.Range(firstColumn, explicitlySized.Length)
                    .Where(index => !explicitlySized[index - firstColumn])
                    .ToArray();
                if (toFit.Length > 0) AutoFitColumnsFor(toFit);
            }
            ApplyTableAlignments(table, options);
        });
    }

    // Explicit names also prevent deferred table registration from restoring source-member names.
    private static IReadOnlyList<string> GetTypedTableColumnNames(IReadOnlyList<string> names, bool headers, ExcelTableOptions? options) =>
        !headers && options?.UseDefaultHeaderlessColumnNames == true
            ? Enumerable.Range(1, names.Count).Select(index => "Column" + index.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray()
            : names;
}

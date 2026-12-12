using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>A table definition part as the owned reader reads it: the attributes and children table reads use.</summary>
    internal sealed class ExcelTablePart {
        internal string? Name { get; set; }
        internal string? DisplayName { get; set; }
        internal string? Reference { get; set; }

        /// <summary>The header row count as written; null when the attribute is absent (one header row).</summary>
        /// <exception cref="FormatException">The attribute is not a number.</exception>
        internal uint? HeaderRowCount => Count(HeaderRowCountText);

        /// <summary>The totals row count as written; null when the attribute is absent.</summary>
        /// <exception cref="FormatException">The attribute is not a number.</exception>
        internal uint? TotalsRowCount => Count(TotalsRowCountText);

        internal string? HeaderRowCountText { get; set; }
        internal string? TotalsRowCountText { get; set; }

        internal bool TotalsRowShown { get; set; }
        internal bool HasAutoFilter { get; set; }
        internal string? AutoFilterReference { get; set; }
        internal string? ColumnCountText { get; set; }

        /// <summary>The largest column a filter column names, or null when one names none the model reads.</summary>
        internal uint? AutoFilterLastColumnId { get; set; } = 0U;
        internal int AutoFilterColumnCount { get; set; }
        internal bool HasStyleInfo { get; set; }
        internal string? StyleName { get; set; }
        internal bool ShowFirstColumn { get; set; }
        internal bool ShowLastColumn { get; set; }
        internal bool ShowRowStripes { get; set; }
        internal bool ShowColumnStripes { get; set; }
        internal List<(string? Name, string? TotalsRowFunction, string? CalculatedColumnFormula)> Columns { get; } = new();

        /// <summary>The part the table was read from.</summary>
        internal string PartName { get; set; } = string.Empty;

        /// <summary>Whether the table feeds a query table, whose fields follow its column names.</summary>
        internal bool HasQueryTable { get; set; }

        internal bool Matches(string nameOrDisplayName) =>
            string.Equals(Name, nameOrDisplayName, StringComparison.OrdinalIgnoreCase)
            || string.Equals(DisplayName, nameOrDisplayName, StringComparison.OrdinalIgnoreCase);

        /// <summary>The table as formulas resolve it.</summary>
        internal ExcelFormulaTable ToFormulaTable() => new ExcelFormulaTable(Name, DisplayName, Reference, HeaderRowCount ?? 1U,
            TotalsRowCount, TotalsRowShown, Columns.ConvertAll(column => column.Name));

        /// <summary>The table as table listings describe it.</summary>
        internal ExcelTableInfo ToInfo(string sheetName, int sheetIndex) {
            string name = Name ?? DisplayName ?? string.Empty;
            var columns = new List<ExcelTableColumnInfo>(Columns.Count);
            for (int index = 0; index < Columns.Count; index++) {
                columns.Add(new ExcelTableColumnInfo(index + 1, Columns[index].Name ?? string.Empty, Columns[index].TotalsRowFunction,
                    Columns[index].CalculatedColumnFormula));
            }
            return new ExcelTableInfo(name, DisplayName ?? name, Reference ?? string.Empty, sheetName, sheetIndex,
                HasStyleInfo ? StyleName : null, (HeaderRowCount ?? 1U) > 0U, (TotalsRowCount ?? 0U) > 0U, HasAutoFilter,
                ShowFirstColumn, ShowLastColumn, ShowRowStripes, ShowColumnStripes, columns);
        }

        /// <summary>Reads a table part's markup, or returns null when its root is not a table.</summary>
        internal static ExcelTablePart? Read(OfficeXmlPullReader reader) {
            ExcelTablePart? table = null;
            bool columnsSeen = false, inColumns = false, inFilter = false, styleSeen = false, filterSeen = false;
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (reader.Depth == 1) {
                    if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "table")) return null;
                    table = new ExcelTablePart {
                        Name = Attribute(reader, "name"),
                        DisplayName = Attribute(reader, "displayName"),
                        Reference = Attribute(reader, "ref"),
                        HeaderRowCountText = Attribute(reader, "headerRowCount"),
                        TotalsRowCountText = Attribute(reader, "totalsRowCount"),
                        TotalsRowShown = IsTrue(reader, "totalsRowShown"),
                    };
                    continue;
                }
                if (table == null) return null;
                if (reader.Depth == 2) {
                    inColumns = inFilter = false;
                    if (reader.NamespaceId != OfficeXmlNamespaces.SpreadsheetML) continue;
                    // The first element of each kind counts.
                    if (reader.LocalNameEquals("tableColumns") && !columnsSeen) {
                        inColumns = columnsSeen = true;
                        table.ColumnCountText = Attribute(reader, "count");
                    } else if (reader.LocalNameEquals("autoFilter") && !filterSeen) {
                        inFilter = filterSeen = table.HasAutoFilter = true;
                        table.AutoFilterReference = Attribute(reader, "ref");
                    } else if (reader.LocalNameEquals("tableStyleInfo") && !styleSeen) {
                        styleSeen = table.HasStyleInfo = true;
                        table.StyleName = Attribute(reader, "name");
                        table.ShowFirstColumn = IsTrue(reader, "showFirstColumn");
                        table.ShowLastColumn = IsTrue(reader, "showLastColumn");
                        table.ShowRowStripes = IsTrue(reader, "showRowStripes");
                        table.ShowColumnStripes = IsTrue(reader, "showColumnStripes");
                    }
                    continue;
                }
                if (reader.Depth == 3 && inFilter && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "filterColumn")) {
                    table.AutoFilterColumnCount++;
                    table.AutoFilterLastColumnId = uint.TryParse(Attribute(reader, "colId"), System.Globalization.NumberStyles.None,
                        System.Globalization.CultureInfo.InvariantCulture, out uint id) && table.AutoFilterLastColumnId is uint last
                        ? Math.Max(last, id) : null;
                }
                if (reader.Depth == 3 && inColumns && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "tableColumn")) {
                    table.Columns.Add((Utilities.ExcelSanitizer.DecodeXString(Attribute(reader, "name") ?? string.Empty), Attribute(reader, "totalsRowFunction"), null));
                }
                if (reader.Depth == 4 && inColumns && table.Columns.Count > 0
                    && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "calculatedColumnFormula") && !reader.IsEmptyElement) {
                    var last = table.Columns[table.Columns.Count - 1];
                    table.Columns[table.Columns.Count - 1] = (last.Name, last.TotalsRowFunction, ReadElementText(reader));
                }
            }
            return table;
        }

        /// <summary>The tables of a worksheet part, in the order of its relationships.</summary>
        internal static List<ExcelTablePart> ReadSheetTables(OfficeOpcPackage package, string worksheetPartName) {
            var tables = new List<ExcelTablePart>();
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(worksheetPartName)) {
                if (!string.Equals(relationship.Type, TableRelationshipType, StringComparison.Ordinal)
                    || relationship.IsExternal || relationship.TargetPartName is not { } target || !package.PartExists(target)) continue;
                OfficeXmlPullReader reader = package.OpenXml(target, out OfficePooledBytes content, processMarkupCompatibility: false);
                using (content) {
                    if (Read(reader) is not { } table) continue;
                    table.PartName = target;
                    foreach (OfficeOpcRelationship child in package.GetRelationships(target)) {
                        if (string.Equals(child.Type, QueryTableRelationshipType, StringComparison.Ordinal)) table.HasQueryTable = true;
                    }
                    tables.Add(table);
                }
            }
            return tables;
        }

        internal const string TableRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "table";
        private const string QueryTableRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "queryTable";

        private static string ReadElementText(OfficeXmlPullReader reader) {
            var text = new OfficeCharBuffer();
            int depth = reader.Depth;
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) break;
                if (reader.NodeKind == OfficeXmlNodeKind.Text) reader.AppendText(text);
            }
            return text.ToString();
        }

        private static string? Attribute(OfficeXmlPullReader reader, string name) =>
            reader.TryGetAttribute(OfficeXmlNamespaces.None, name, out string value) ? value : null;

        // Parsed when read, so an invalid count fails each read the same way.
        private static uint? Count(string? text) => text == null ? null : System.Xml.XmlConvert.ToUInt32(text);

        private static bool IsTrue(OfficeXmlPullReader reader, string name) =>
            reader.TryGetAttribute(OfficeXmlNamespaces.None, name, out string value) && value.Trim(XmlWhitespace) is "1" or "true";

        // Boolean attributes are read as XmlConvert reads xsd:boolean, ignoring surrounding XML whitespace.
        private static readonly char[] XmlWhitespace = { ' ', '\t', '\n', '\r' };
    }
}

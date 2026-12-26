using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>A link to another workbook, a DDE topic or an OLE object, decoded from an External Link part (MS-XLSB 2.1.7.25).</summary>
    internal sealed class XlsbExternalLink {
        internal XlsbExternalLink(byte[] markup, bool isWorkbook, IReadOnlyList<string> sheetNames, IReadOnlyList<(string Name, int Sheet)> names) {
            Markup = markup;
            IsWorkbook = isWorkbook;
            SheetNames = sheetNames;
            Names = names;
        }

        /// <summary>The same link as a SpreadsheetML externalLink part.</summary>
        internal byte[] Markup { get; }

        internal bool IsWorkbook { get; }

        /// <summary>The sheets of the linked workbook that formulas refer to by position.</summary>
        internal IReadOnlyList<string> SheetNames { get; }

        /// <summary>The defined names of the linked workbook, or the items of a DDE or OLE link, with the sheet they belong to or -1.</summary>
        internal IReadOnlyList<(string Name, int Sheet)> Names { get; }

        /// <summary>The number that stands for the link in formula text, as in <c>[1]Sheet1!A1</c>.</summary>
        internal int Number { get; set; }

        /// <summary>The External Link part, without a leading slash.</summary>
        internal string PartName { get; set; } = string.Empty;

        /// <summary>The workbook relationship that the supporting link record names.</summary>
        internal string RelationshipId { get; set; } = string.Empty;

        /// <summary>Where the link points to, under the ids that the markup uses.</summary>
        internal IReadOnlyCollection<XlsbPackageRelationship> Relationships { get; set; } = Array.Empty<XlsbPackageRelationship>();

        /// <summary>The sheet or sheets of an external reference, in front of the exclamation mark, or null when the link has no such sheet.</summary>
        internal string? SheetQualifier(int first, int last) {
            if (first < 0 || last < 0 || first >= SheetNames.Count || last >= SheetNames.Count) return null;
            return ExcelDocument.StoredSheetQualifier(Number, first == last ? SheetNames[first] : SheetNames[first] + ":" + SheetNames[last]);
        }

        /// <summary>A name of the linked workbook, or an item of the DDE or OLE link, as formula text.</summary>
        internal string? NameText(uint oneBasedIndex) {
            if (oneBasedIndex == 0 || oneBasedIndex > (uint)Names.Count) return null;
            (string name, int sheet) = Names[(int)oneBasedIndex - 1];
            if (sheet >= 0) return SheetQualifier(sheet, sheet) + name;
            return "[" + Number.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]!"
                + (IsPlainName(name) ? name : "'" + name.Replace("'", "''") + "'");
        }

        private static bool IsPlainName(string name) => name.Length != 0
            && (char.IsLetter(name[0]) || name[0] is '_' or '\\') && name.All(static value => char.IsLetterOrDigit(value) || value is '_' or '.' or '\\' or '?');
    }
}

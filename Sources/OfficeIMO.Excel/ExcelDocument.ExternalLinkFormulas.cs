using System.Globalization;
using System.Security;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const string ExternalLinkPathRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

        /// <summary>The largest range whose cells a new link lists for <see cref="ExcelExternalLink.UpdateCachedValues"/>.</summary>
        internal const int MaximumListedExternalCells = 10000;

        /// <summary>Whether a formula used an external link, so the save drops links no formula uses any more.</summary>
        private bool _authoredExternalLinks;

        /// <summary>
        /// Stores the workbook references of a formula, such as <c>[Book2.xlsx]Sheet1!A1</c> or
        /// <c>'C:\Data\[Book2.xlsx]Sheet 1'!B2:B5</c>, as Excel does: by the number of an external link, as in
        /// <c>[1]Sheet1!A1</c>. A link is created for a target the workbook does not link yet, and the sheet and the cells
        /// the formula reads are added to it.
        /// </summary>
        internal string StoreExternalWorkbookReferences(string formula) {
            if (formula.IndexOf('[') < 0) return formula;
            List<AuthoredExternalReference>? references = FindAuthoredExternalReferences(formula);
            if (references == null) return formula;
            return Locking.ExecuteWrite(EnsureLock(), () => {
                OpenDeferredPackage("External link creation");
                List<LinkedWorkbook> links = ReadLinkedWorkbooks();
                var stored = new StringBuilder(formula.Length);
                int copied = 0;
                foreach (AuthoredExternalReference reference in references) {
                    LinkedWorkbook link = FindLinkedWorkbook(links, reference.Directory, reference.File)
                        ?? CreateLinkedWorkbook(links, LinkTarget(reference.Directory, reference.File));
                    int sheetId = EnsureLinkedSheet(link.Part, reference.Sheet);
                    ListLinkedCells(link.Part, sheetId, reference.Reference);
                    stored.Append(formula, copied, reference.Start - copied);
                    stored.Append(StoredSheetQualifier(link.Index, reference.Sheet));
                    copied = reference.End;
                }
                stored.Append(formula, copied, formula.Length - copied);
                _authoredExternalLinks = true;
                MarkMetadataPartChanged();
                return stored.ToString();
            });
        }

        /// <summary>
        /// Shows the workbook references of a stored formula as they were written: <c>[1]Sheet1!A1</c> becomes
        /// <c>[Book2.xlsx]Sheet1!A1</c>, or <c>'C:\Data\[Book2.xlsx]Sheet1'!A1</c> for a link with a folder.
        /// </summary>
        internal string ShowExternalWorkbookReferences(string formula) {
            if (formula.IndexOf('[') < 0) return formula;
            List<StoredExternalReference>? references = FindStoredExternalReferences(formula);
            if (references == null) return formula;
            Dictionary<int, string> targets = Locking.ExecuteRead(EnsureLock(), () => {
                var map = new Dictionary<int, string>();
                foreach ((int index, ExcelPartRef part) in ExternalLinkParts()) {
                    if (TryReadLinkTarget(part, out string? target)) map[index] = target!;
                }
                return map;
            });
            if (targets.Count == 0) return formula;

            var shown = new StringBuilder(formula.Length + 16);
            int copied = 0;
            foreach (StoredExternalReference reference in references) {
                if (!targets.TryGetValue(reference.Index, out string? target)) continue;
                (string directory, string file) = SplitLinkTarget(target);
                shown.Append(formula, copied, reference.Start - copied);
                if (reference.Quoted) {
                    // '[1]Sheet 1'! keeps its quotes; only the workbook inside them changes.
                    shown.Append('\'').Append(EscapeQuoted(directory)).Append('[').Append(EscapeQuoted(file)).Append(']');
                    copied = reference.SheetStart;
                } else if (directory.Length == 0 && file.IndexOf('\'') < 0) {
                    shown.Append('[').Append(file).Append(']');
                    copied = reference.SheetStart;
                } else {
                    shown.Append('\'').Append(EscapeQuoted(directory)).Append('[').Append(EscapeQuoted(file)).Append(']')
                        .Append(formula, reference.SheetStart, reference.End - reference.SheetStart).Append('\'');
                    copied = reference.End;
                }
            }
            if (copied == 0) return formula;
            shown.Append(formula, copied, formula.Length - copied);
            return shown.ToString();
        }

        /// <summary>Whether a formula refers to another workbook, by name or by link number.</summary>
        internal static bool UsesAnotherWorkbook(string formula) =>
            formula.IndexOf('[') >= 0
            && (FindAuthoredExternalReferences(formula) != null || FindStoredExternalReferences(formula) != null);

        /// <summary>
        /// Drops the workbook links no formula, defined name, conditional format, data validation, table or chart uses any
        /// more, as Excel does, and renumbers the links after them. Runs only once a formula named another workbook.
        /// </summary>
        private void RemoveUnusedExternalLinks() {
            if (!_authoredExternalLinks) return;
            Locking.ExecuteWrite(EnsureLock(), () => {
                List<(int Index, ExcelPartRef Part)> parts = ExternalLinkParts();
                if (parts.Count == 0) return;
                var used = new HashSet<int>();
                foreach (OfficeXmlNode name in ExcelPartRef.Workbook(this).Root
                    .Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames").Children(OfficeXmlNamespaces.SpreadsheetML, "definedName")) {
                    CollectExternalLinkIndexes(name.InnerText, used);
                }
                foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                    foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(sheet.GetOrCreateSheetData())) {
                        CollectExternalLinkIndexes(cell.CellFormula?.Text, used);
                    }
                    OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
                    foreach (OfficeXmlNode formula in WorksheetFormulaElements(worksheet).Concat(OfficeFormulaElements(worksheet))) {
                        CollectExternalLinkIndexes(formula.InnerText, used);
                    }
                    foreach (OfficeXmlNode threshold in FormulaThresholds(worksheet)) CollectExternalLinkIndexes(threshold.Attribute("val"), used);
                    ExcelPartRef worksheetPart = ExcelPartRef.WorksheetForMetadata(sheet);
                    foreach (ExcelPartRef table in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                        foreach (OfficeXmlNode formula in TableFormulaElements(table.Root)) CollectExternalLinkIndexes(formula.InnerText, used);
                    }
                    CollectChartExternalLinkIndexes(worksheetPart.Drawings, used);
                }
                foreach (ExcelPartRef chartsheet in ExcelPartRef.ChartsheetParts(this)) CollectChartExternalLinkIndexes(chartsheet.Drawings, used);

                for (int position = parts.Count - 1; position >= 0; position--) {
                    (int index, ExcelPartRef part) = parts[position];
                    if (used.Contains(index) || !part.Exists || part.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "externalBook").IsNone) continue;
                    RemoveExternalLink(index, part, parts.Count);
                    parts.RemoveAt(position);
                }
            });
        }

        /// <summary>Leaves the links as they are on save, as after importing formulas from another format.</summary>
        internal void KeepUnusedExternalLinks() => _authoredExternalLinks = false;

        private static void CollectChartExternalLinkIndexes(ExcelPartRef drawings, HashSet<int> used) {
            if (!drawings.Exists) return;
            foreach (ExcelPartRef chart in ChartParts(drawings)) {
                foreach (OfficeXmlNode formula in ChartFormulaElements(chart.Root)) CollectExternalLinkIndexes(formula.InnerText, used);
            }
        }

        internal static void CollectExternalLinkIndexes(string? formula, HashSet<int> used) {
            if (string.IsNullOrEmpty(formula) || formula!.IndexOf('[') < 0) return;
            ExcelFormulaReferenceRewriter.RewriteOutsideStrings(formula, segment => {
                for (int position = 0; position < segment.Length; position++) {
                    if (segment[position] == '['
                        && TryReadExternalWorkbookIndex(segment, position, out int index, out int close)
                        && LooksLikeExternalWorkbookReference(segment, position, close)) {
                        used.Add(index);
                    }
                }
                return segment;
            });
        }

        private sealed class LinkedWorkbook {
            internal LinkedWorkbook(int index, ExcelPartRef part, string target) {
                Index = index;
                Part = part;
                Target = target;
            }

            internal int Index { get; }
            internal ExcelPartRef Part { get; }
            internal string Target { get; }
        }

        private List<LinkedWorkbook> ReadLinkedWorkbooks() {
            var links = new List<LinkedWorkbook>();
            foreach ((int index, ExcelPartRef part) in ExternalLinkParts()) {
                if (TryReadLinkTarget(part, out string? target)) links.Add(new LinkedWorkbook(index, part, target!));
            }
            return links;
        }

        /// <summary>The stored target of a link to another workbook.</summary>
        private static bool TryReadLinkTarget(ExcelPartRef part, out string? target) {
            target = null;
            if (!part.Exists) return false;
            OfficeXmlNode book = part.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "externalBook");
            string? id = book.Exists ? book.Attribute(OfficeXmlNamespaces.Relationships, "id") : null;
            if (id == null || part.GetExternalRelationshipUri(id) is not { } uri) return false;
            target = ExcelPartRef.TargetText(uri);
            return target.Length > 0;
        }

        /// <summary>
        /// The link to the workbook in <paramref name="directory"/>: the one with the same folder and file, or for a file
        /// written without a folder, the first link to a file of that name.
        /// </summary>
        private static LinkedWorkbook? FindLinkedWorkbook(List<LinkedWorkbook> links, string directory, string file) {
            string wanted = TargetKey(directory, file);
            foreach (LinkedWorkbook link in links) {
                (string linkDirectory, string linkFile) = SplitLinkTarget(link.Target);
                if (string.Equals(TargetKey(linkDirectory, linkFile), wanted, StringComparison.OrdinalIgnoreCase)) return link;
            }
            if (directory.Length > 0) return null;
            foreach (LinkedWorkbook link in links) {
                if (string.Equals(SplitLinkTarget(link.Target).File, file, StringComparison.OrdinalIgnoreCase)) return link;
            }
            return null;
        }

        private static string TargetKey(string directory, string file) => directory.Replace('\\', '/') + file;

        private LinkedWorkbook CreateLinkedWorkbook(List<LinkedWorkbook> links, string target) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            ExcelPartRef part = workbookPart.AddExternalWorkbookPart();
            string relationshipId = part.AddExternalReference(ExternalLinkPathRelationship, ExcelPartRef.ToUri(target));
            part.FeedMetadata("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + "<externalBook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\""
                + SecurityElement.Escape(relationshipId) + "\"/></externalLink>");

            using (BeginDefinedNameEdit()) {
                OfficeXmlNode workbook = workbookPart.Root;
                OfficeXmlNode references = workbook.Child(ns, "externalReferences");
                if (references.IsNone) {
                    references = workbook.CreateElement(ns, "externalReferences");
                    OpenXmlWorkbookElementOrder.InsertInOrder(workbook, references);
                }
                OfficeXmlNode reference = references.Append(references.CreateElement(ns, "externalReference"));
                reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbookPart.GetIdOfPart(part));
                MarkPackageDirty();
                SaveWorkbookScopedChange(true);
            }

            var link = new LinkedWorkbook(ExternalLinkParts().Count, part, target);
            links.Add(link);
            return link;
        }

        /// <summary>Adds the sheet to the link's sheet names when it is new, and returns its position there.</summary>
        private static int EnsureLinkedSheet(ExcelPartRef part, string sheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode book = part.Root.Child(ns, "externalBook");
            OfficeXmlNode names = book.Child(ns, "sheetNames");
            if (names.IsNone) names = InsertLinkElement(book, "sheetNames");
            int position = 0;
            foreach (OfficeXmlNode name in names.Children(ns, "sheetName")) {
                if (string.Equals(name.Attribute("val"), sheet, StringComparison.OrdinalIgnoreCase)) return position;
                position++;
            }
            names.Append(names.CreateElement(ns, "sheetName")).SetAttribute("val", sheet);
            return position;
        }

        /// <summary>
        /// Lists the cells a reference reads in the link's cached values, without a value, so
        /// <see cref="ExcelExternalLink.UpdateCachedValues"/> can fill them in. Names, whole rows and columns and ranges
        /// larger than <see cref="MaximumListedExternalCells"/> cells are not listed.
        /// </summary>
        private static void ListLinkedCells(ExcelPartRef part, int sheetId, string reference) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            string address = reference.Replace("$", string.Empty);
            int r1, c1, r2, c2;
            if (ExcelA1.TryParseCellReferenceFast(address.AsSpan(), out r1, out c1)) {
                r2 = r1;
                c2 = c1;
            } else if (!ExcelA1.TryParseStrictRange(address, out r1, out c1, out r2, out c2)) {
                return;
            }
            if (r2 < r1) (r1, r2) = (r2, r1);
            if (c2 < c1) (c1, c2) = (c2, c1);
            if ((long)(r2 - r1 + 1) * (c2 - c1 + 1) > MaximumListedExternalCells) return;

            OfficeXmlNode book = part.Root.Child(ns, "externalBook");
            OfficeXmlNode dataSet = book.Child(ns, "sheetDataSet");
            if (dataSet.IsNone) dataSet = InsertLinkElement(book, "sheetDataSet");
            OfficeXmlNode sheetData = default;
            OfficeXmlNode after = default;
            foreach (OfficeXmlNode candidate in dataSet.Children(ns, "sheetData")) {
                int id = candidate.Int32Attribute("sheetId") ?? -1;
                if (id == sheetId) {
                    sheetData = candidate;
                    break;
                }
                if (id > sheetId) {
                    after = candidate;
                    break;
                }
            }
            if (sheetData.IsNone) {
                sheetData = dataSet.CreateElement(ns, "sheetData");
                sheetData.SetAttribute("sheetId", sheetId.ToString(CultureInfo.InvariantCulture));
                sheetData = after.Exists ? dataSet.InsertBefore(sheetData, after) : dataSet.Append(sheetData);
            }

            for (int row = r1; row <= r2; row++) {
                OfficeXmlNode rowElement = FindOrInsertOrdered(sheetData, "row", row, node => node.Int32Attribute("r") ?? 0,
                    created => created.SetAttribute("r", row.ToString(CultureInfo.InvariantCulture)));
                for (int column = c1; column <= c2; column++) {
                    string cellReference = ExcelA1.CellReference(row, column);
                    FindOrInsertOrdered(rowElement, "cell", column, node => ExcelA1.ParseColumnIndexFromCellReference(node.Attribute("r")),
                        created => created.SetAttribute("r", cellReference));
                }
            }
        }

        private static OfficeXmlNode FindOrInsertOrdered(OfficeXmlNode parent, string name, int key, Func<OfficeXmlNode, int> keyOf,
            Action<OfficeXmlNode> initialize) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode before = default;
            foreach (OfficeXmlNode child in parent.Children(ns, name)) {
                int childKey = keyOf(child);
                if (childKey == key) return child;
                if (childKey > key) {
                    before = child;
                    break;
                }
            }
            OfficeXmlNode element = parent.CreateElement(ns, name);
            initialize(element);
            return before.Exists ? parent.InsertBefore(element, before) : parent.Append(element);
        }

        /// <summary>Inserts <c>sheetNames</c> or <c>sheetDataSet</c> in its place among the external book's children.</summary>
        private static OfficeXmlNode InsertLinkElement(OfficeXmlNode book, string name) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode element = book.CreateElement(ns, name);
            OfficeXmlNode before = name == "sheetNames"
                ? FirstExisting(book.Child(ns, "definedNames"), book.Child(ns, "sheetDataSet"))
                : default;
            return before.Exists ? book.InsertBefore(element, before) : book.Append(element);
        }

        private static OfficeXmlNode FirstExisting(OfficeXmlNode first, OfficeXmlNode second) => first.Exists ? first : second;

        /// <summary>The <c>[n]Sheet!</c> qualifier Excel stores, quoted when the sheet name needs it.</summary>
        internal static string StoredSheetQualifier(int index, string sheet) {
            string number = index.ToString(CultureInfo.InvariantCulture);
            return SheetNameNeedsQuotes(sheet)
                ? "'[" + number + "]" + EscapeQuoted(sheet) + "'!"
                : "[" + number + "]" + sheet + "!";
        }

        internal static bool SheetNameNeedsQuotes(string sheet) {
            if (sheet.Length == 0 || !(char.IsLetter(sheet[0]) || sheet[0] == '_')) return true;
            foreach (char character in sheet) {
                if (!char.IsLetterOrDigit(character) && character != '_' && character != '.') return true;
            }
            return ExcelA1.IsCellReferenceName(sheet)
                || string.Equals(sheet, "TRUE", StringComparison.OrdinalIgnoreCase)
                || string.Equals(sheet, "FALSE", StringComparison.OrdinalIgnoreCase);
        }

        private static string EscapeQuoted(string text) => text.Replace("'", "''");

        /// <summary>
        /// The relationship target Excel stores for a workbook written as <paramref name="directory"/> and
        /// <paramref name="file"/>: the file alone, a relative path with forward slashes, a POSIX path or URL as written, or
        /// a <c>file:///</c> URI for a Windows drive or network path.
        /// </summary>
        private static string LinkTarget(string directory, string file) {
            if (directory.Length == 0) return file;
            bool windowsDrive = directory.Length >= 3 && char.IsLetter(directory[0]) && directory[1] == ':' && directory[2] is '\\' or '/';
            bool network = directory.StartsWith("\\\\", StringComparison.Ordinal);
            if (windowsDrive || network) return "file:///" + directory + file;
            if (directory[0] == '/' || directory.IndexOf("://", StringComparison.Ordinal) > 0) return directory + file;
            return directory.Replace('\\', '/') + file;
        }

        /// <summary>The folder, with its trailing separator, and the file name of a stored link target.</summary>
        private static (string Directory, string File) SplitLinkTarget(string target) {
            string path = target;
            if (path.StartsWith("file:///", StringComparison.OrdinalIgnoreCase)) {
                string rest = path.Substring("file:///".Length);
                bool windows = rest.Length >= 2 && char.IsLetter(rest[0]) && rest[1] == ':' || rest.StartsWith("\\\\", StringComparison.Ordinal);
                path = windows ? rest : "/" + rest.TrimStart('/');
            }
            int separator = Math.Max(path.LastIndexOf('/'), path.LastIndexOf('\\'));
            return separator < 0 ? (string.Empty, path) : (path.Substring(0, separator + 1), path.Substring(separator + 1));
        }

        private readonly struct AuthoredExternalReference {
            internal AuthoredExternalReference(int start, int end, string directory, string file, string sheet, string reference) {
                Start = start;
                End = end;
                Directory = directory;
                File = file;
                Sheet = sheet;
                Reference = reference;
            }

            /// <summary>Where the qualifier starts: its opening quote or bracket.</summary>
            internal int Start { get; }

            /// <summary>Just after the qualifier's <c>!</c>.</summary>
            internal int End { get; }
            internal string Directory { get; }
            internal string File { get; }
            internal string Sheet { get; }

            /// <summary>The cell or range after the <c>!</c>.</summary>
            internal string Reference { get; }
        }

        /// <summary>
        /// Finds the references to another workbook written by name: <c>[Book.xlsx]Sheet!A1</c>,
        /// <c>'[Book.xlsx]Sheet 1'!A1:B2</c> and <c>'C:\Data\[Book.xlsx]Sheet'!A1</c>. References to several sheets,
        /// names defined in the other workbook and qualifiers that are already link numbers are left as written.
        /// </summary>
        private static List<AuthoredExternalReference>? FindAuthoredExternalReferences(string formula) {
            List<AuthoredExternalReference>? found = null;
            int depth = 0;
            for (int position = 0; position < formula.Length; position++) {
                char current = formula[position];
                if (current == '"') {
                    position = SkipStringLiteral(formula, position);
                    continue;
                }
                if (depth > 0) {
                    if (current == '[') depth++;
                    else if (current == ']') depth--;
                    continue;
                }
                if (current == '\'') {
                    int close = QuotedEnd(formula, position);
                    if (close < 0) return found;
                    // The second half of a sheet range, '[Book.xlsx]First':'[Book.xlsx]Last'!A1, stays as written.
                    if ((position == 0 || formula[position - 1] != ':') && close + 1 < formula.Length && formula[close + 1] == '!'
                        && TrySplitQuotedWorkbookQualifier(formula.Substring(position + 1, close - position - 1).Replace("''", "'"),
                            out string directory, out string file, out string sheet)
                        && TryReadReferenceAfterQualifier(formula, close + 2, out string reference)) {
                        (found ??= new List<AuthoredExternalReference>()).Add(
                            new AuthoredExternalReference(position, close + 2, directory, file, sheet, reference));
                    }
                    position = close;
                    continue;
                }
                if (current != '[') continue;
                if (position > 0 && (char.IsLetterOrDigit(formula[position - 1]) || formula[position - 1] is '_' or '.' or ']' or '[' or '@' or ':')) {
                    depth = 1;
                    continue;
                }
                int end = formula.IndexOf(']', position + 1);
                if (end < 0) return found;
                string name = formula.Substring(position + 1, end - position - 1);
                int bang = end + 1;
                while (bang < formula.Length && IsUnquotedSheetCharacter(formula[bang])) bang++;
                if (!IsWorkbookFileName(name) || bang == end + 1 || bang >= formula.Length || formula[bang] != '!'
                    || !TryReadReferenceAfterQualifier(formula, bang + 1, out string cells)) {
                    depth = 1;
                    continue;
                }
                (found ??= new List<AuthoredExternalReference>()).Add(new AuthoredExternalReference(position, bang + 1, string.Empty, name,
                    formula.Substring(end + 1, bang - end - 1), cells));
                position = bang;
            }
            return found;
        }

        private static bool TrySplitQuotedWorkbookQualifier(string qualifier, out string directory, out string file, out string sheet) {
            directory = file = sheet = string.Empty;
            int open = qualifier.IndexOf('[');
            int close = open < 0 ? -1 : qualifier.IndexOf(']', open + 1);
            if (close < 0 || qualifier.IndexOf('[', open + 1) >= 0 || qualifier.IndexOf(']', close + 1) >= 0) return false;
            file = qualifier.Substring(open + 1, close - open - 1);
            sheet = qualifier.Substring(close + 1);
            directory = qualifier.Substring(0, open);
            // A sheet range, '[Book.xlsx]Jan:Mar'!A1, stays as written.
            return IsWorkbookFileName(file) && sheet.Length > 0 && sheet.IndexOf(':') < 0;
        }

        /// <summary>A workbook file name rather than a link number, which is all digits.</summary>
        private static bool IsWorkbookFileName(string name) {
            if (name.Length == 0) return false;
            foreach (char character in name) {
                if (!char.IsDigit(character)) return name.IndexOf('[') < 0 && name.IndexOfAny(new[] { '"', '*', '?' }) < 0;
            }
            return false;
        }

        private static bool IsUnquotedSheetCharacter(char character) => char.IsLetterOrDigit(character) || character is '_' or '.';

        /// <summary>Reads a cell, range, whole-column or whole-row reference after a sheet qualifier.</summary>
        private static bool TryReadReferenceAfterQualifier(string formula, int start, out string reference) {
            int end = start;
            while (end < formula.Length && (char.IsLetterOrDigit(formula[end]) || formula[end] is '$' or ':')) end++;
            reference = formula.Substring(start, end - start);
            if (reference.Length == 0 || end < formula.Length && (formula[end] is '(' or '_' or '.' or '!' or '[')) return false;
            string address = reference.Replace("$", string.Empty);
            return ExcelA1.TryParseCellReferenceFast(address.AsSpan(), out _, out _)
                || ExcelA1.TryParseStrictRange(address, out _, out _, out _, out _)
                || ExcelA1.TryParseWholeColumnRange(address, out _, out _)
                || ExcelA1.TryParseWholeRowRange(address, out _, out _);
        }

        private readonly struct StoredExternalReference {
            internal StoredExternalReference(int start, int sheetStart, int end, int index, bool quoted) {
                Start = start;
                SheetStart = sheetStart;
                End = end;
                Index = index;
                Quoted = quoted;
            }

            /// <summary>Where the qualifier starts: its opening quote or bracket.</summary>
            internal int Start { get; }

            /// <summary>Just after the <c>[n]</c>.</summary>
            internal int SheetStart { get; }

            /// <summary>At the <c>!</c> of an unquoted qualifier.</summary>
            internal int End { get; }
            internal int Index { get; }
            internal bool Quoted { get; }
        }

        /// <summary>Finds the <c>[n]Sheet!</c> and <c>'[n]Sheet'!</c> qualifiers of a stored formula, without sheet ranges.</summary>
        private static List<StoredExternalReference>? FindStoredExternalReferences(string formula) {
            List<StoredExternalReference>? found = null;
            for (int position = 0; position < formula.Length; position++) {
                char current = formula[position];
                if (current == '"') {
                    position = SkipStringLiteral(formula, position);
                    continue;
                }
                if (current == '\'') {
                    int close = QuotedEnd(formula, position);
                    if (close < 0) return found;
                    if (close + 1 < formula.Length && formula[close + 1] == '!' && position + 1 < formula.Length && formula[position + 1] == '['
                        && TryReadExternalWorkbookIndex(formula, position + 1, out int quotedIndex, out int quotedEnd)
                        && quotedEnd + 1 < close && formula.IndexOf(':', quotedEnd + 1, close - quotedEnd - 1) < 0) {
                        (found ??= new List<StoredExternalReference>()).Add(new StoredExternalReference(position, quotedEnd + 1, close, quotedIndex, quoted: true));
                    }
                    position = close;
                    continue;
                }
                if (current != '[' || position > 0 && (char.IsLetterOrDigit(formula[position - 1]) || formula[position - 1] is '_' or '.' or ']' or '[' or '@')) {
                    continue;
                }
                if (!TryReadExternalWorkbookIndex(formula, position, out int index, out int end)) continue;
                int bang = end + 1;
                while (bang < formula.Length && IsUnquotedSheetCharacter(formula[bang])) bang++;
                if (bang == end + 1 || bang >= formula.Length || formula[bang] != '!') continue;
                (found ??= new List<StoredExternalReference>()).Add(new StoredExternalReference(position, end + 1, bang, index, quoted: false));
                position = bang;
            }
            return found;
        }

        private static int SkipStringLiteral(string formula, int start) {
            for (int position = start + 1; position < formula.Length; position++) {
                if (formula[position] != '"') continue;
                if (position + 1 < formula.Length && formula[position + 1] == '"') {
                    position++;
                    continue;
                }
                return position;
            }
            return formula.Length;
        }

        /// <summary>The closing quote of a quoted name that starts at <paramref name="start"/>, or -1.</summary>
        private static int QuotedEnd(string formula, int start) {
            for (int position = start + 1; position < formula.Length; position++) {
                if (formula[position] != '\'') continue;
                if (position + 1 < formula.Length && formula[position + 1] == '\'') {
                    position++;
                    continue;
                }
                return position;
            }
            return -1;
        }
    }
}

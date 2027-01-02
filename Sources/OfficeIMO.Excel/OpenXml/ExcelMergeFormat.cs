using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>How sheets, rows, cells and names correspond between versions of a workbook.</summary>
    internal sealed class ExcelMergeFormat : OfficePackageMergeFormat {
        private static readonly XNamespace S = ExcelMergeStyles.S;
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly HashSet<string> Containers = new(StringComparer.Ordinal) {
            "workbook", "sheets", "definedNames", "worksheet", "sheetData", "row", "mergeCells", "hyperlinks", "dataValidations", "tableParts", "personList", "ThreadedComments"
        };
        private static readonly HashSet<string> IgnoredElements = new(StringComparer.Ordinal) {
            "fileVersion", "bookViews", "calcPr", "revisionPtr", "customWorkbookViews", "fileRecoveryPr", "dimension", "selection"
        };
        private static readonly string[] WorkbookOrder = {
            "fileVersion", "fileSharing", "workbookPr", "AlternateContent", "revisionPtr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr",
            "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"
        };
        private static readonly string[] WorksheetOrder = {
            "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
            "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
            "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"
        };

        private sealed class Book {
            internal Book(OfficeMergeVersion version) {
                StylesPart = version.Single(version.MainPart, "styles");
                Styles = new ExcelMergeStyles(StylesPart == null ? null : version.Root(StylesPart));
                Strings = version.Single(version.MainPart, "sharedStrings") is { } strings && version.Root(strings) is { } root ? root.Elements(S + "si").ToArray() : Array.Empty<XElement>();
                SheetIds = Sheets(version).Select(static sheet => (string?)sheet.Attribute("sheetId") ?? string.Empty).ToList();
            }

            internal string? StylesPart { get; }
            internal ExcelMergeStyles Styles { get; }
            internal XElement[] Strings { get; }
            internal List<string> SheetIds { get; set; }
        }

        private sealed class SheetScope {
            internal SheetScope(string sheetId) => SheetId = sheetId;
            internal string SheetId { get; }
        }

        private readonly Func<string, int, int, string> _translateFormula;
        /// <summary>What a local version that renamed or removed a sheet referred to itself.</summary>
        private HashSet<string>? _brokenBefore;

        /// <param name="translateFormula">Moves the relative references of a formula by rows and columns.</param>
        internal ExcelMergeFormat(Func<string, int, int, string> translateFormula) => _translateFormula = translateFormula;

        private static Book BookOf(OfficeMergeVersion version) => (Book)(version.State ??= new Book(version));

        private static IEnumerable<XElement> Sheets(OfficeMergeVersion version) => version.Root(version.MainPart)!.Elements(S + "sheets").Elements(S + "sheet");

        private static string? PartOf(OfficeMergeVersion version, XElement sheet) => (string?)sheet.Attribute(R + "id") is { } id
            && version.Relationships(version.MainPart).TryGetValue(id, out OfficeOpcRelationship? relationship) ? version.Target(relationship, version.MainPart) : null;

        // ---- Shape of the markup -----------------------------------------------------------------------------------

        internal override bool IsContainer(XElement element) => Containers.Contains(element.Name.LocalName);

        internal override string? IdentityOf(XElement element) => element.Name.LocalName switch {
            "sheet" => (string?)element.Attribute("sheetId"),
            "row" or "c" => (string?)element.Attribute("r"),
            "definedName" => element.Annotation<SheetScope>()?.SheetId + "/" + (string?)element.Attribute("name"),
            "mergeCell" or "hyperlink" => (string?)element.Attribute("ref"),
            "dataValidation" => (string?)element.Attribute("sqref"),
            "person" or "threadedComment" => (string?)element.Attribute("id"),
            _ => null
        };

        internal override long? OrderOf(XElement parent, XElement child) {
            switch (parent.Name.LocalName) {
                case "worksheet":
                    return Place(WorksheetOrder, child);
                case "workbook":
                    return Place(WorkbookOrder, child);
                case "sheetData":
                    return (long?)child.Attribute("r");
                case "row":
                    return Column(child);
                default:
                    return null;
            }

            static long? Place(string[] order, XElement child) {
                // On a sheet, newer content such as form controls stands in alternate content.
                string name = child.Name.LocalName == "AlternateContent" && order == WorksheetOrder ? child.Elements().Elements().FirstOrDefault()?.Name.LocalName ?? string.Empty : child.Name.LocalName;
                return Array.IndexOf(order, name) is var place && place >= 0 ? place : null;
            }
        }

        private static int Column(XElement cell) => ExcelA1.TryParseCellReferenceFast((string?)cell.Attribute("r"), out _, out int column) ? column : 0;

        internal override bool KeepsBothAdditions(XElement parent) => true;

        internal override bool IsIgnored(XElement element) => element.Name.LocalName switch {
            "c" => !element.HasElements && (string?)element.Attribute("s") is null or "0",
            "row" => element.Attributes().All(attribute => attribute.Name == "r" || attribute.IsNamespaceDeclaration || IsIgnored(attribute)) && element.Elements().All(IsIgnored),
            // In the workbook it only holds the folder the file was saved in.
            "AlternateContent" => element.Parent?.Name.LocalName == "workbook",
            _ => IgnoredElements.Contains(element.Name.LocalName)
        };

        internal override bool IsIgnored(XAttribute attribute) {
            switch (attribute.Name.LocalName) {
                case "spans" or "dyDescent" or "uid" or "topLeftCell" or "tabSelected" or "zoomScale" or "zoomScaleNormal" or "zoomScaleSheetLayoutView" or "zoomScalePageLayoutView" or "count" or "defaultThemeVersion":
                    return true;
                case "ht":
                    // Excel measures a row again unless someone set its height.
                    return attribute.Parent?.Attribute("customHeight") == null;
                default:
                    return false;
            }
        }

        internal override bool IsIgnoredRelationship(string type) => type is "calcChain" or "sharedStrings" or "styles" or "volatileDependencies" or "printerSettings" or "thumbnail" or "sheetMetadata";

        internal override void Normalize(OfficeMergeVersion version, string part, XElement root) {
            if (root.Name != S + "worksheet" || root.Element(S + "sheetData") is not { } data) return;
            var shared = new Dictionary<string, (int Row, int Column, string Formula)>(StringComparer.Ordinal);
            int row = 0;
            foreach (XElement line in data.Elements(S + "row")) {
                row = (int?)line.Attribute("r") ?? row + 1;
                line.SetAttributeValue("r", row);
                int column = 0;
                foreach (XElement cell in line.Elements(S + "c")) {
                    column = ExcelA1.TryParseCellReferenceFast((string?)cell.Attribute("r"), out _, out int named) ? named : column + 1;
                    cell.SetAttributeValue("r", ExcelA1.CellReference(row, column));
                    // Cells that share a formula depend on the first one, which the other version can change.
                    if (cell.Element(S + "f") is not { } formula || (string?)formula.Attribute("t") != "shared" || (string?)formula.Attribute("si") is not { } group) continue;
                    if (formula.Value.Length > 0) shared[group] = (row, column, formula.Value);
                    else if (shared.TryGetValue(group, out (int Row, int Column, string Formula) first)) formula.Value = _translateFormula(first.Formula, row - first.Row, column - first.Column);
                    else continue;
                    formula.RemoveAttributes();
                }
                Keep(line);
            }
            Keep(data);

            // Rows and cells that say nothing would stand beside one the other version fills in.
            void Keep(XElement parent) {
                if (!parent.Elements().Any(IsIgnored)) return;
                List<XNode> kept = parent.Nodes().Where(node => node is not XElement element || !IsIgnored(element)).ToList();
                parent.RemoveNodes();
                parent.Add(kept);
            }
        }

        // ---- Meaning -----------------------------------------------------------------------------------------------

        internal override OfficeMergeHash? ReplaceMeaning(OfficeMergeVersion version, string part, XElement element) => element.Name != S + "c" ? null
            : OfficeMergeHash.Start.Add((string?)element.Attribute("r") ?? string.Empty).Add(BookOf(version).Styles.Format((string?)element.Attribute("s"))).Add(ContentOf(version, element));

        /// <summary>What a cell holds: its formula, or its value. The result of a formula is calculated again.</summary>
        private static string ContentOf(OfficeMergeVersion version, XElement? cell) {
            if (cell == null) return string.Empty;
            if (cell.Element(S + "f") is { } formula) return "=" + formula.Value + "|" + (string?)formula.Attribute("t") + (string?)formula.Attribute("ref") + (string?)cell.Attribute("cm");
            string? value = (string?)cell.Element(S + "v");
            switch ((string?)cell.Attribute("t")) {
                case "s":
                    return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < BookOf(version).Strings.Length ? Text(BookOf(version).Strings[index]) : "missing";
                case "inlineStr":
                    return cell.Element(S + "is") is { } inline ? Text(inline) : string.Empty;
                case "str":
                    return "text " + value;
                case null or "n":
                    return value == null ? string.Empty : "number " + (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? number.ToString("R", CultureInfo.InvariantCulture) : value);
                case { } type:
                    return type + " " + value;
            }

            static string Text(XElement item) => item.Elements(S + "r").Any() ? "rich " + string.Concat(item.Elements(S + "r").Select(ExcelMergeStyles.Canonical)) : "text " + string.Concat(item.Elements(S + "t").Select(static text => text.Value));
        }

        internal override string? MeaningOf(OfficeMergeVersion version, string part, XAttribute attribute) {
            string name = attribute.Name.LocalName;
            if (name == "s" && attribute.Parent!.Name == S + "row" || name == "style" && attribute.Parent!.Name == S + "col") return BookOf(version).Styles.Format(attribute.Value);
            if (IsDifferential(name)) return BookOf(version).Styles.Differential(attribute.Value);
            return name == "localSheetId" ? attribute.Parent!.Annotation<SheetScope>()?.SheetId : null;
        }

        private static bool IsDifferential(string name) => name == "dxfId" || name.EndsWith("DxfId", StringComparison.Ordinal);

        internal override bool? MergeFacets(OfficePackageMerge merge, (string Ancestor, string Local, string Incoming) parts, XElement? ancestor, XElement local, XElement incoming, Func<XElement> import) {
            if (local.Name != S + "c") return null;
            string FormatOf(OfficeMergeVersion version, XElement? cell) => BookOf(version).Styles.Format((string?)cell?.Attribute("s"));
            (string before, string mine, string theirs) = (ContentOf(merge.Ancestor, ancestor), ContentOf(merge.Local, local), ContentOf(merge.Incoming, incoming));
            (string look, string myLook, string theirLook) = (FormatOf(merge.Ancestor, ancestor), FormatOf(merge.Local, local), FormatOf(merge.Incoming, incoming));
            bool takeContent = theirs != before && theirs != mine, takeLook = theirLook != look && theirLook != myLook;
            if (takeContent && mine != before || takeLook && myLook != look) return false;
            XElement copy = import();
            if (takeLook) local.SetAttributeValue("s", (string?)copy.Attribute("s"));
            if (!takeContent) return true;
            foreach (string name in new[] { "t", "cm", "vm" }) local.SetAttributeValue(name, (string?)copy.Attribute(name));
            local.ReplaceNodes(copy.Nodes());
            return true;
        }

        // ---- Correspondence ----------------------------------------------------------------------------------------

        internal override void Prepare(OfficePackageMerge merge) {
            if (!NamesOf(merge.Ancestor).IsSubsetOf(NamesOf(merge.Local))) _brokenBefore = new HashSet<string>(References(merge.Local, merge.Local.Package.PartNames).Select(static reference => reference.Text), StringComparer.Ordinal);
            SeparateNewSheets(merge);
            foreach (OfficeMergeVersion version in new[] { merge.Ancestor, merge.Local, merge.Incoming }) {
                Book book = BookOf(version);
                foreach (XElement name in version.Root(version.MainPart)!.Elements(S + "definedNames").Elements(S + "definedName")) {
                    if ((int?)name.Attribute("localSheetId") is { } index && index < book.SheetIds.Count) name.AddAnnotation(new SheetScope(book.SheetIds[index]));
                }
            }
            (string a, string l, string i) = (merge.Ancestor.MainPart, merge.Local.MainPart, merge.Incoming.MainPart);
            foreach (string type in new[] { "theme", "person", "connections" }) merge.AlignSingle(type, type, a, l, i);

            Dictionary<string, string?> local = Parts(merge.Local), incoming = Parts(merge.Incoming);
            var sheets = new List<(XElement Sheet, string A, string L, string I)>();
            foreach (XElement sheet in Sheets(merge.Ancestor)) {
                string id = (string?)sheet.Attribute("sheetId") ?? string.Empty;
                if (PartOf(merge.Ancestor, sheet) is not { } old) continue;
                local.TryGetValue(id, out string? mine);
                incoming.TryGetValue(id, out string? theirs);
                merge.Align("sheet " + id, old, mine, theirs);
                foreach (string type in new[] { "comments", "threadedComment" }) merge.AlignSingle(type + " " + id, type, old, mine, theirs);
                if (mine != null && theirs != null && merge.Ancestor.Root(old)?.Name == S + "worksheet") sheets.Add((sheet, old, mine, theirs));
            }
            foreach ((XElement sheet, string old, string mine, string theirs) in sheets) {
                string name = (string?)sheet.Attribute("name") ?? string.Empty;
                RefuseMovedCells(merge, name, old, merge.Incoming, theirs, merge.Local, mine, sheets.Select(entry => (entry.A, entry.L)).ToList());
                RefuseMovedCells(merge, name, old, merge.Local, mine, merge.Incoming, theirs, sheets.Select(entry => (entry.A, entry.I)).ToList());
            }

            static Dictionary<string, string?> Parts(OfficeMergeVersion version) {
                var parts = new Dictionary<string, string?>(StringComparer.Ordinal);
                foreach (XElement sheet in Sheets(version)) parts[(string?)sheet.Attribute("sheetId") ?? string.Empty] = PartOf(version, sheet);
                return parts;
            }
        }

        /// <summary>Two people who each add a sheet both take the next free number.</summary>
        private static void SeparateNewSheets(OfficePackageMerge merge) {
            List<string> known = BookOf(merge.Ancestor).SheetIds, mine = BookOf(merge.Local).SheetIds, theirs = BookOf(merge.Incoming).SheetIds;
            int next = known.Concat(mine).Concat(theirs).Select(static id => int.TryParse(id, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : 0).DefaultIfEmpty().Max();
            foreach (XElement sheet in Sheets(merge.Incoming)) {
                string id = (string?)sheet.Attribute("sheetId") ?? string.Empty;
                if (known.Contains(id) || !mine.Contains(id)) continue;
                XElement other = Sheets(merge.Local).First(candidate => (string?)candidate.Attribute("sheetId") == id);
                if ((string?)other.Attribute("name") == (string?)sheet.Attribute("name") && PartOf(merge.Local, other) is { } own && PartOf(merge.Incoming, sheet) is { } part
                    && merge.Local.Hash(own, merge.Local.Root(own)!) == merge.Incoming.Hash(part, merge.Incoming.Root(part)!)) continue;
                sheet.SetAttributeValue("sheetId", ++next);
            }
            BookOf(merge.Incoming).SheetIds = Sheets(merge.Incoming).Select(static sheet => (string?)sheet.Attribute("sheetId") ?? string.Empty).ToList();
        }

        /// <summary>
        /// Inserted, removed or sorted rows and columns give cells new addresses. The other version's changes to cells that
        /// moved, and its new formulas that refer to them, would land in the wrong place.
        /// </summary>
        private static void RefuseMovedCells(OfficePackageMerge merge, string name, string ancestorPart, OfficeMergeVersion moving, string movingPart,
            OfficeMergeVersion other, string otherPart, List<(string Ancestor, string Other)> sheets) {
            if (moving.Hash(movingPart, moving.Root(movingPart)!) == merge.Ancestor.Hash(ancestorPart, merge.Ancestor.Root(ancestorPart)!)) return;
            List<(int Row, int Column, string Content)> before = Cells(merge.Ancestor, ancestorPart), after = Cells(moving, movingPart);
            int row = FirstMoved(before, after, static cell => cell.Row, static cell => cell.Column), column = FirstMoved(before, after, static cell => cell.Column, static cell => cell.Row);
            if (row == int.MaxValue && column == int.MaxValue) return;

            List<(int Row, int Column, string Content)> theirs = Cells(other, otherPart, looks: true), old = Cells(merge.Ancestor, ancestorPart, looks: true);
            foreach ((int Row, int Column, string Content) cell in theirs.Except(old).Concat(old.Except(theirs))) {
                if (cell.Row < row && cell.Column < column) continue;
                Refuse(ExcelA1.CellReference(cell.Row, cell.Column), name);
                return;
            }
            // What belongs to a range, such as a merged area or a rule, names cells that moved too.
            string? changed = Features(merge.Ancestor, ancestorPart).Concat(Features(other, otherPart)).Select(static feature => feature.Key).Distinct()
                .FirstOrDefault(key => Features(merge.Ancestor, ancestorPart).TryGetValue(key, out OfficeMergeHash was) != Features(other, otherPart).TryGetValue(key, out OfficeMergeHash now) || was != now);
            if (changed != null) {
                merge.Conflict("sheet \"" + name + "\" (" + changed + ")", OfficeMergeConflictKind.Unsupported);
                return;
            }
            HashSet<string> Names(OfficeMergeVersion version) => new(version.Root(version.MainPart)!.Elements(S + "definedNames").Elements(S + "definedName")
                .Where(item => Mentions(item.Value, name)).Select(static item => (string?)item.Attribute("name") + "=" + item.Value), StringComparer.Ordinal);
            if (Names(other).Except(Names(merge.Ancestor)).FirstOrDefault() is { } defined) {
                merge.Conflict("name \"" + defined.Substring(0, defined.IndexOf('=')) + "\"", OfficeMergeConflictKind.Unsupported);
                return;
            }
            foreach ((string oldPart, string newPart) in sheets) {
                foreach ((int Row, int Column, string Content) cell in Cells(other, newPart).Except(Cells(merge.Ancestor, oldPart))) {
                    if (cell.Content.StartsWith("=", StringComparison.Ordinal) && (oldPart == ancestorPart ? cell.Content.Any(char.IsDigit) : Mentions(cell.Content, name))) {
                        Refuse(ExcelA1.CellReference(cell.Row, cell.Column), NameOf(other, newPart));
                        return;
                    }
                }
            }

            void Refuse(string address, string sheet) {
                string location = sheet + "!" + address;
                string? Value(OfficeMergeVersion version, string part) => version.Root(part)!.Element(S + "sheetData")?.Elements(S + "row").Elements(S + "c").FirstOrDefault(cell => (string?)cell.Attribute("r") == address) is { } cell ? Display(version, cell) : null;
                merge.Conflict(location, OfficeMergeConflictKind.Unsupported, sheet == name ? Value(merge.Ancestor, ancestorPart) : null,
                    sheet == name ? Value(merge.Local, other == merge.Local ? otherPart : movingPart) : null, sheet == name ? Value(merge.Incoming, other == merge.Local ? movingPart : otherPart) : null);
            }

            static List<(int, int, string)> Cells(OfficeMergeVersion version, string part, bool looks = false) {
                var cells = new List<(int, int, string)>();
                foreach (XElement line in version.Root(part)!.Elements(S + "sheetData").Elements(S + "row")) {
                    // A hidden, resized or formatted row counts as its first cell.
                    if (looks && RowLook(version, part, line) is { Length: > 0 } row) cells.Add(((int)line.Attribute("r")!, 1, row));
                    foreach (XElement cell in line.Elements(S + "c")) {
                        string content = ContentOf(version, cell);
                        if (looks) content += "\u0002" + BookOf(version).Styles.Format((string?)cell.Attribute("s"));
                        if (content.Length > 0 && ExcelA1.TryParseCellReferenceFast((string?)cell.Attribute("r"), out int number, out int column)) cells.Add((number, column, content));
                    }
                }
                return cells;
            }

            static string RowLook(OfficeMergeVersion version, string part, XElement line) => string.Join("|", line.Attributes()
                .Where(attribute => attribute.Name != "r" && version.IsMeaningful(attribute)).Select(attribute => attribute.Name.LocalName + "=" + version.Value(part, attribute)));

            Dictionary<string, OfficeMergeHash> Features(OfficeMergeVersion version, string part) {
                var features = new Dictionary<string, OfficeMergeHash>(StringComparer.Ordinal);
                void Add(string key, OfficeMergeHash hash) => features[key] = (features.TryGetValue(key, out OfficeMergeHash known) ? known : OfficeMergeHash.Start).Add(hash);
                foreach (XElement element in version.Root(part)!.Elements()) {
                    if (IsPlaced(element.Name.LocalName) || element.Name.LocalName == "cols" && column != int.MaxValue) Add(element.Name.LocalName, version.Hash(part, element));
                }
                foreach (string type in new[] { "comments", "threadedComment" }) {
                    if (version.Single(part, type) is { } comments && version.Root(comments) is { } root) Add("comments", version.Hash(comments, root));
                }
                return features;
            }

            static bool IsPlaced(string element) => element is "protectedRanges" or "autoFilter" or "sortState" or "mergeCells" or "conditionalFormatting" or "dataValidations" or "hyperlinks" or "rowBreaks"
                or "colBreaks" or "cellWatches" or "ignoredErrors" or "drawing" or "AlternateContent" or "controls" or "oleObjects" or "tableParts" or "extLst";
        }

        /// <summary>The first row or column whose values now stand somewhere else.</summary>
        private static int FirstMoved(List<(int Row, int Column, string Content)> before, List<(int Row, int Column, string Content)> after,
            Func<(int Row, int Column, string Content), int> line, Func<(int Row, int Column, string Content), int> place) {
            Dictionary<string, int> old = Lines(before), now = Lines(after);
            int first = int.MaxValue;
            foreach (KeyValuePair<string, int> entry in old) {
                if (entry.Value > 0 && now.TryGetValue(entry.Key, out int moved) && moved > 0 && moved != entry.Value) first = Math.Min(first, Math.Min(entry.Value, moved));
            }
            return first;

            // Formulas change when cells move, so a line is known by its values. One that repeats says nothing.
            Dictionary<string, int> Lines(List<(int Row, int Column, string Content)> cells) {
                var lines = new Dictionary<string, int>(StringComparer.Ordinal);
                foreach (var group in cells.Where(static cell => !cell.Content.StartsWith("=", StringComparison.Ordinal)).GroupBy(line)) {
                    string key = string.Join("\u0001", group.OrderBy(place).Select(cell => place(cell).ToString(CultureInfo.InvariantCulture) + cell.Content));
                    lines[key] = lines.ContainsKey(key) ? -1 : group.Key;
                }
                return lines;
            }
        }

        private static bool Mentions(string formula, string sheet) =>
            formula.IndexOf(sheet + "!", StringComparison.OrdinalIgnoreCase) >= 0 || formula.IndexOf(sheet.Replace("'", "''") + "'!", StringComparison.OrdinalIgnoreCase) >= 0;

        // ---- Copying and finishing ---------------------------------------------------------------------------------

        internal override void Import(OfficePackageMerge merge, string incomingPart, XElement copy) {
            Book source = BookOf(merge.Incoming), target = BookOf(merge.Local);
            foreach (XElement element in copy.DescendantsAndSelf()) {
                if (element.Name == S + "c") {
                    if (element.Attribute("s") is { } style) style.Value = target.Styles.ImportFormat(source.Styles, style.Value);
                    if ((string?)element.Attribute("t") == "s" && int.TryParse((string?)element.Element(S + "v"), NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < source.Strings.Length) {
                        element.SetAttributeValue("t", "inlineStr");
                        element.ReplaceNodes(new XElement(S + "is", source.Strings[index].Nodes()));
                    }
                    if ((element.Attribute("cm") ?? element.Attribute("vm")) != null && !SameMetadata(merge)) merge.Conflict(Describe(merge.Incoming, incomingPart, element), OfficeMergeConflictKind.Unsupported);
                } else if (element.Name == S + "row" && element.Attribute("s") is { } rowStyle) rowStyle.Value = target.Styles.ImportFormat(source.Styles, rowStyle.Value);
                else if (element.Name == S + "col" && element.Attribute("style") is { } columnStyle) columnStyle.Value = target.Styles.ImportFormat(source.Styles, columnStyle.Value);
                else if (element.Name == S + "definedName" && (int?)element.Attribute("localSheetId") is { } sheet && sheet < source.SheetIds.Count) element.AddAnnotation(new SheetScope(source.SheetIds[sheet]));
                foreach (XAttribute attribute in element.Attributes()) {
                    if (IsDifferential(attribute.Name.LocalName)) attribute.Value = target.Styles.ImportDifferential(source.Styles, attribute.Value);
                }
            }
        }

        private static bool SameMetadata(OfficePackageMerge merge) {
            XElement? Root(OfficeMergeVersion version) => version.Single(version.MainPart, "sheetMetadata") is { } part ? version.Root(part) : null;
            return XNode.DeepEquals(Root(merge.Local), Root(merge.Incoming));
        }

        internal override void Finish(OfficePackageMerge merge) {
            OfficeMergeVersion local = merge.Local;
            Book book = BookOf(local);
            XElement workbook = local.Root(local.MainPart)!;
            List<XElement> sheets = Sheets(local).ToList();
            foreach (IGrouping<string, XElement> same in sheets.GroupBy(static sheet => (string?)sheet.Attribute("name") ?? string.Empty, StringComparer.OrdinalIgnoreCase)) {
                if (same.Count() > 1) merge.Conflict("sheet \"" + same.Key + "\"", OfficeMergeConflictKind.BothChanged);
            }

            // Names that belong to one sheet point to it by position.
            List<string> order = sheets.Select(static sheet => (string?)sheet.Attribute("sheetId") ?? string.Empty).ToList();
            foreach (XElement name in workbook.Elements(S + "definedNames").Elements(S + "definedName").ToList()) {
                if (name.Annotation<SheetScope>() is not { } scope) continue;
                int position = order.IndexOf(scope.SheetId);
                if (position < 0) name.Remove();
                else if ((int?)name.Attribute("localSheetId") != position) name.SetAttributeValue("localSheetId", position);
                else continue;
                merge.MarkChanged(local.MainPart);
            }

            if (book.Styles.ImportTableStyles(BookOf(merge.Incoming).Styles, BookOf(merge.Ancestor).Styles) is { } tableStyle)
                merge.Conflict("table style \"" + tableStyle + "\"", OfficeMergeConflictKind.BothChanged);
            foreach (string style in book.Styles.ImportNamedStyles(BookOf(merge.Incoming).Styles, BookOf(merge.Ancestor).Styles))
                merge.Conflict("cell style \"" + style + "\"", OfficeMergeConflictKind.BothChanged);
            if (book.Styles.IsChanged && book.StylesPart != null) merge.MarkChanged(book.StylesPart);
            foreach (XElement sheet in sheets) {
                // A sheet copied from the other version is not read here and keeps what it had.
                if (PartOf(local, sheet) is { } part && local.IsAligned(part) && local.Root(part) is { } root && root.Name == S + "worksheet") FinishSheet(merge, (string?)sheet.Attribute("name") ?? string.Empty, part, root);
            }
            SeparateTables(merge, sheets);

            // The saved results can depend on cells of the other version.
            XElement? calculation = workbook.Element(S + "calcPr");
            if (calculation == null) {
                calculation = new XElement(S + "calcPr");
                int place = Array.IndexOf(WorkbookOrder, "calcPr");
                workbook.Elements().Last(element => Array.IndexOf(WorkbookOrder, element.Name.LocalName) is var other && other >= 0 && other < place).AddAfterSelf(calculation);
            }
            calculation.SetAttributeValue("fullCalcOnLoad", "1");
            merge.MarkChanged(local.MainPart);
            if (local.Single(local.MainPart, "calcChain") is { } chain) merge.RemovePart(chain);
        }

        private static void FinishSheet(OfficePackageMerge merge, string name, string part, XElement root) {
            if (!merge.IsChanged(part)) return;
            if (root.Element(S + "dimension") is { } dimension) {
                int top = int.MaxValue, left = int.MaxValue, bottom = 0, right = 0;
                foreach (XElement cell in root.Elements(S + "sheetData").Elements(S + "row").Elements(S + "c")) {
                    if (!ExcelA1.TryParseCellReferenceFast((string?)cell.Attribute("r"), out int row, out int column)) continue;
                    (top, left, bottom, right) = (Math.Min(top, row), Math.Min(left, column), Math.Max(bottom, row), Math.Max(right, column));
                }
                string first = bottom == 0 ? "A1" : ExcelA1.CellReference(top, left), last = bottom == 0 ? "A1" : ExcelA1.CellReference(bottom, right);
                dimension.SetAttributeValue("ref", first == last ? first : first + ":" + last);
            }
            foreach (XElement list in root.Elements().Where(static element => element.Name.LocalName is "mergeCells" or "dataValidations" or "tableParts" or "hyperlinks").ToList()) {
                if (!list.HasElements) list.Remove();
                else if (list.Attribute("count") != null) list.SetAttributeValue("count", list.Elements().Count());
            }
            List<string> merged = root.Elements(S + "mergeCells").Elements(S + "mergeCell").Select(static cell => (string?)cell.Attribute("ref") ?? string.Empty).ToList();
            if (Overlap(merged) is { } range) merge.Conflict(name + "!" + range, OfficeMergeConflictKind.BothChanged);
        }

        /// <summary>A reference to a sheet that the other version renamed or removed would be broken.</summary>
        internal override void Verify(OfficePackageMerge merge, IReadOnlyCollection<string> parts) {
            HashSet<string> names = NamesOf(merge.Local);
            string[] lost = NamesOf(merge.Ancestor).Where(name => !names.Contains(name)).ToArray();
            if (lost.Length == 0) return;
            // What the version without the sheet left pointing to it was broken before.
            var accepted = new HashSet<string>(StringComparer.Ordinal);
            if (_brokenBefore != null) accepted.UnionWith(_brokenBefore);
            if (lost.Any(name => !NamesOf(merge.Incoming).Contains(name))) accepted.UnionWith(References(merge.Incoming, merge.Incoming.Package.PartNames).Select(static reference => reference.Text));
            foreach ((string part, XElement element, string text) in References(merge.Local, parts)) {
                if (accepted.Contains(text) || !lost.Any(name => text == name || Mentions(text, name))) continue;
                XElement? place = element.AncestorsAndSelf().FirstOrDefault(static item => item.Attribute("r") != null || item.Attribute("sqref") != null || item.Attribute("ref") != null);
                merge.Conflict(element.Name == S + "definedName" ? Describe(merge.Local, part, element) : place != null && NameOf(merge.Local, part) != part ? Describe(merge.Local, part, place)
                    : Sheets(merge.Local).Select(sheet => PartOf(merge.Local, sheet)).Contains(part) ? "sheet \"" + NameOf(merge.Local, part) + "\"" : part,
                    OfficeMergeConflictKind.DeletedAndChanged, null, element.Name.LocalName == "f" ? "=" + text : text);
                return;
            }
        }

        private static HashSet<string> NamesOf(OfficeMergeVersion version) => new(Sheets(version).Select(static sheet => (string?)sheet.Attribute("name") ?? string.Empty), StringComparer.OrdinalIgnoreCase);

        private static IEnumerable<(string Part, XElement Element, string Text)> References(OfficeMergeVersion version, IEnumerable<string> parts) {
            foreach (string part in parts.ToList()) {
                if (version.Package.GetContentType(part) is not { } type || !(type.Contains("spreadsheetml") || type.Contains("drawingml.chart") || type.Contains("chartex")) || type.Contains("sharedStrings") || type.Contains("styles")
                    || version.Root(part) is not { } root) continue;
                foreach (XElement element in root.DescendantsAndSelf()) {
                    string? text = element.Name.LocalName switch {
                        "f" or "formula" or "formula1" or "formula2" or "definedName" => element.Value,
                        "hyperlink" => (string?)element.Attribute("location"),
                        "worksheetSource" => (string?)element.Attribute("sheet"),
                        _ => null
                    };
                    if (!string.IsNullOrEmpty(text)) yield return (part, element, text!);
                }
            }
        }

        /// <summary>Tables have numbers and names that are unique in the workbook, and can't overlap.</summary>
        private static void SeparateTables(OfficePackageMerge merge, List<XElement> sheets) {
            OfficeMergeVersion local = merge.Local;
            var tables = new List<(string Sheet, string Part, XElement Root)>();
            foreach (XElement sheet in sheets) {
                if (PartOf(local, sheet) is not { } part) continue;
                foreach (OfficeOpcRelationship relationship in local.Relationships(part).Values) {
                    if (OfficeMergeVersion.TypeOf(relationship) == "table" && local.Target(relationship, part) is { } target && merge.IsInUse(part, relationship.Id) && local.Root(target) is { } root)
                        tables.Add(((string?)sheet.Attribute("name") ?? string.Empty, target, root));
                }
            }
            foreach (IGrouping<string, (string Sheet, string Part, XElement Root)> group in tables.GroupBy(static table => table.Sheet)) {
                if (Overlap(group.Select(static table => (string?)table.Root.Attribute("ref") ?? string.Empty).ToList()) is { } range) merge.Conflict(group.Key + "!" + range, OfficeMergeConflictKind.BothChanged);
            }
            var ids = new HashSet<string?>();
            var names = new HashSet<string?>(StringComparer.OrdinalIgnoreCase);
            int next = tables.Select(static table => (int?)table.Root.Attribute("id") ?? 0).DefaultIfEmpty().Max();
            foreach ((string sheet, string part, XElement root) in tables) {
                if (!names.Add((string?)root.Attribute("displayName"))) merge.Conflict("table \"" + (string?)root.Attribute("displayName") + "\"", OfficeMergeConflictKind.BothChanged);
                if (ids.Add((string?)root.Attribute("id"))) continue;
                root.SetAttributeValue("id", ++next);
                ids.Add((string?)root.Attribute("id"));
                merge.MarkChanged(part);
            }
        }

        private static string? Overlap(List<string> ranges) {
            var taken = new List<(int Top, int Left, int Bottom, int Right)>();
            foreach (string range in ranges) {
                string[] ends = range.Split(':');
                if (!ExcelA1.TryParseCellReferenceFast(ends[0], out int top, out int left) || !ExcelA1.TryParseCellReferenceFast(ends[ends.Length - 1], out int bottom, out int right)) continue;
                if (taken.Any(other => top <= other.Bottom && bottom >= other.Top && left <= other.Right && right >= other.Left)) return range;
                taken.Add((top, left, bottom, right));
            }
            return null;
        }

        // ---- Naming ------------------------------------------------------------------------------------------------

        private static string NameOf(OfficeMergeVersion version, string part) =>
            (string?)Sheets(version).FirstOrDefault(sheet => string.Equals(PartOf(version, sheet), part, StringComparison.OrdinalIgnoreCase))?.Attribute("name") ?? part;

        internal override string Describe(OfficeMergeVersion version, string part, XElement element) {
            if (element.Name == S + "sheet") return "sheet \"" + (string?)element.Attribute("name") + "\"";
            if (element.Name == S + "definedName") return "name \"" + (string?)element.Attribute("name") + "\"";
            if (part == version.MainPart) return element.Parent == null ? "workbook" : "workbook (" + element.Name.LocalName + ")";
            string sheet = NameOf(version, part);
            if (element.Name == S + "row") return sheet + "!" + (string?)element.Attribute("r") + ":" + (string?)element.Attribute("r");
            if (((string?)element.Attribute("r") ?? (string?)element.Attribute("ref") ?? (string?)element.Attribute("sqref")) is { } address) return sheet + "!" + address;
            return element.Parent == null ? "sheet \"" + sheet + "\"" : "sheet \"" + sheet + "\" (" + element.Name.LocalName + ")";
        }

        internal override string? TextOf(OfficeMergeVersion version, XElement element) =>
            element.Name == S + "c" ? Display(version, element) : element.Name == S + "definedName" ? element.Value : null;

        private static string? Display(OfficeMergeVersion version, XElement cell) {
            if (cell.Element(S + "f") is { } formula) return "=" + formula.Value;
            string? value = (string?)cell.Element(S + "v");
            if ((string?)cell.Attribute("t") == "s" && int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < BookOf(version).Strings.Length)
                return string.Concat(BookOf(version).Strings[index].Descendants(S + "t").Where(static text => text.Parent!.Name != S + "rPh").Select(static text => text.Value));
            return value ?? (cell.Element(S + "is") is { } inline ? string.Concat(inline.Descendants(S + "t").Select(static text => text.Value)) : null);
        }
    }
}

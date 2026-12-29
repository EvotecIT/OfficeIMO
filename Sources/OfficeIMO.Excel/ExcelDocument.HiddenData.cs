using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Finds metadata, personal information and hidden data, the way Office's Document Inspector does, without changing the workbook.</summary>
        public OfficeHiddenDataReport InspectHiddenData() => CollectHiddenData(null);

        /// <summary>Removes the selected categories of metadata and hidden data, then reports what was found and what happened to each item. Save the workbook to keep the result.</summary>
        /// <param name="options">Categories to remove; defaults to <see cref="OfficeHiddenDataKinds.Default"/>, which keeps hidden sheets, rows, columns and names.</param>
        public OfficeHiddenDataReport RemoveHiddenData(OfficeHiddenDataOptions? options = null) {
            OfficeHiddenDataReport report = CollectHiddenData(options ?? new OfficeHiddenDataOptions());
            if (report.Changed) {
                DisqualifyDirectDataSetFastSaveState();
                MarkPackagePropertiesDirty();
                MarkApplicationPropertiesDirty();
                MarkPackageDirty();
            }
            return report;
        }

        private const string DataMashupNamespace = "http://schemas.microsoft.com/DataMashup";

        private OfficeHiddenDataReport CollectHiddenData(OfficeHiddenDataOptions? removal) {
            ExposeMaterializedWorkbookForInspection();
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            var collector = new OfficeHiddenDataCollector("Excel", removal);

            CollectExcelComments(collector);
            CollectExcelHiddenContent(collector);
            CollectExcelIdentities(workbook, collector);
            CollectHiddenPackageProperties(collector);
            CollectExcelExternalLinks(workbook, collector);
            CollectExcelPivotCacheSources(workbook, collector);
            CollectHiddenPackagePayloads(collector);
            return collector.Build();
        }

        private void CollectExcelComments(OfficeHiddenDataCollector collector) {
            foreach (ExcelSheet sheet in Sheets) {
                IReadOnlyList<ExcelThreadedCommentInfo> messages = sheet.GetThreadedComments();
                var ids = new HashSet<string>(messages.Select(message => message.Id ?? string.Empty), StringComparer.OrdinalIgnoreCase);
                foreach (ExcelThreadedCommentInfo comment in messages) {
                    // A reply goes with the message it answers, unless that one is missing.
                    if (comment.Id == null || comment.ParentId != null && ids.Contains(comment.ParentId)) continue;
                    string id = comment.Id;
                    collector.Add(OfficeHiddenDataKinds.Comments, sheet.Name + "!" + comment.CellReference,
                        "Threaded comment by " + (comment.Author ?? "unknown author"), comment.Text,
                        () => sheet.RemoveThreadedComment(id, removeReplies: true));
                }

                foreach (ExcelCommentInfo note in sheet.GetNotesOutsideThreads()) {
                    string reference = note.CellReference;
                    collector.Add(OfficeHiddenDataKinds.Comments, sheet.Name + "!" + reference,
                        "Note by " + (note.Author ?? "unknown author"), note.Text, () => sheet.ClearComment(reference));
                }
            }
        }

        private void CollectExcelHiddenContent(OfficeHiddenDataCollector collector) {
            ExcelWorkbookInfo snapshot = Inspect();
            var hiddenSheetNames = new HashSet<string>(snapshot.Worksheets.Where(sheet => sheet.Hidden).Select(sheet => sheet.Name), StringComparer.OrdinalIgnoreCase);

            foreach (ExcelNamedRangeInfo name in ReadNamedRanges(includeBuiltIn: false, includeHidden: true)) {
                bool pointsAtHiddenSheet = hiddenSheetNames.Any(sheetName => ReferencesSheet(name.Reference, sheetName));
                if (!name.Hidden && !pointsAtHiddenSheet) continue;
                string description = name.Hidden ? "Hidden defined name '" + name.Name + "'" : "Defined name '" + name.Name + "' pointing to a hidden sheet";
                ExcelSheet? scope = name.SheetName == null ? null : Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, name.SheetName, StringComparison.OrdinalIgnoreCase));
                string definedName = name.Name;
                collector.Add(OfficeHiddenDataKinds.HiddenContent, name.SheetName ?? "Workbook", description, name.Reference,
                    () => RemoveNamedRange(definedName, scope, save: false));
            }

            foreach (ExcelWorksheetInfo worksheet in snapshot.Worksheets.Where(sheet => !sheet.Hidden)) {
                ExcelSheet sheet = this[worksheet.Name];
                foreach (int row in worksheet.Rows.Where(row => row.Hidden).Select(row => row.Index).OrderByDescending(index => index).ToList()) {
                    collector.Add(OfficeHiddenDataKinds.HiddenContent, worksheet.Name + "!" + row.ToString(CultureInfo.InvariantCulture) + ":" + row.ToString(CultureInfo.InvariantCulture),
                        "Hidden row", null, () => sheet.DeleteRows(row));
                }
                foreach (ExcelColumnInfo column in worksheet.Columns.Where(column => column.Hidden).OrderByDescending(column => column.StartIndex).ToList()) {
                    int first = column.StartIndex;
                    int count = column.EndIndex - column.StartIndex + 1;
                    if (count > 1024) {
                        collector.Add(OfficeHiddenDataKinds.HiddenContent, worksheet.Name, "Hidden column range " + ColumnRange(first, column.EndIndex), null,
                            null, "Hidden column ranges this wide usually hide the unused part of the sheet; they are left in place.");
                        continue;
                    }
                    collector.Add(OfficeHiddenDataKinds.HiddenContent, worksheet.Name + "!" + ColumnRange(first, column.EndIndex),
                        count == 1 ? "Hidden column" : "Hidden columns", null, () => sheet.DeleteColumns(first, count));
                }
            }

            foreach (ExcelWorksheetInfo worksheet in snapshot.Worksheets.Where(sheet => sheet.Hidden)) {
                string name = worksheet.Name;
                collector.Add(OfficeHiddenDataKinds.HiddenContent, name,
                    worksheet.VisibilityState == "veryHidden" ? "Very hidden worksheet" : "Hidden worksheet", null, () => RemoveSheet(name));
            }
        }

        // Matches the sheet as a whole reference token, so a hidden "Data" doesn't match "RawData!" or "[1]Data!".
        private static bool ReferencesSheet(string reference, string sheetName) =>
            Regex.IsMatch(reference,
                @"(?<![\w.'\]])(?:" + Regex.Escape(sheetName) + "|'" + Regex.Escape(sheetName.Replace("'", "''")) + "')!",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static string ColumnRange(int first, int last) =>
            ExcelA1.ColumnIndexToLetters(first) + ":" + ExcelA1.ColumnIndexToLetters(last);

        private static void CollectExcelIdentities(ExcelPartRef workbook, OfficeHiddenDataCollector collector) {
            const string personRelationship = "http://schemas.microsoft.com/office/2017/10/relationships/person";
            const string threadedNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef[] worksheets = workbook.PartsOfKind(ExcelPartKind.Worksheet).ToArray();
            bool threadedCommentsInUse = worksheets.SelectMany(worksheet => worksheet.PartsOfKind(ExcelPartKind.ThreadedComments))
                .Select(part => part.Root).Any(root => root.FirstChild.Exists || HasMiscellaneousPartChildren(root));
            foreach (ExcelPartRef part in workbook.Parts.Select(pair => pair.Part)
                .Where(part => part.RelationshipType == personRelationship).ToArray()) {
                OfficeXmlNode[] people = part.Root.Children().ToList().Where(person => person.Is(threadedNamespace, "person")).ToArray();
                if (!threadedCommentsInUse) {
                    string names = string.Join(", ", people.Select(person => person.Attribute("displayName")));
                    collector.Add(OfficeHiddenDataKinds.PersonalIdentities, part.Uri.ToString(), "Threaded comment authors no comment refers to", names,
                        () => workbook.DeletePart(part));
                    continue;
                }
                foreach (OfficeXmlNode person in people) {
                    string? name = person.Attribute("displayName");
                    if (collector.Removal != null && name == collector.Removal.AnonymousAuthor && !person.HasAttribute("userId")) continue;
                    collector.Add(OfficeHiddenDataKinds.PersonalIdentities, part.Uri.ToString(), "Threaded comment author", name, () => {
                        person.SetAttribute("displayName", collector.Removal!.AnonymousAuthor);
                        person.RemoveAttribute("userId");
                        person.RemoveAttribute("providerId");
                    }, removedOutcome: OfficeHiddenDataOutcome.Anonymized);
                }
            }

            foreach (ExcelPartRef worksheet in worksheets) {
                ExcelPartRef comments = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments);
                OfficeXmlNode authors = comments.Root.Child(spreadsheet, "authors");
                foreach (OfficeXmlNode author in authors.Children(spreadsheet, "author").ToList()) {
                    string name = author.InnerText;
                    // Excel links a note behind its threaded comment through a tc={id} author.
                    if (name.Length == 0 || name.StartsWith("tc=", StringComparison.OrdinalIgnoreCase)) continue;
                    if (collector.Removal != null && name == collector.Removal.AnonymousAuthor) continue;
                    collector.Add(OfficeHiddenDataKinds.PersonalIdentities, comments.Uri.ToString(), "Note author", name,
                        () => author.SetInnerText(collector.Removal!.AnonymousAuthor), removedOutcome: OfficeHiddenDataOutcome.Anonymized);
                }
            }
        }

        private static void CollectExcelExternalLinks(ExcelPartRef workbook, OfficeHiddenDataCollector collector) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.ExternalWorkbook)) {
                string location = part.Uri.ToString();
                OfficeXmlNode book = part.Root.Child(spreadsheet, "externalBook");
                string? id = book.Attribute(OfficeXmlNamespaces.Relationships, "id");
                string? path = id == null ? null : part.GetExternalRelationshipUri(id)?.OriginalString;
                collector.Add(OfficeHiddenDataKinds.ExternalReferences, location, "External workbook link", path, null,
                    "Formulas refer to this link; break the links in Excel to remove the path.");
                OfficeXmlNode cache = book.Child(spreadsheet, "sheetDataSet");
                if (cache.FirstChild.Exists || HasMiscellaneousPartChildren(cache)) {
                    collector.Add(OfficeHiddenDataKinds.ExternalReferences, location, "Cached values from the external workbook", path, cache.Remove);
                }
            }
        }

        private static void CollectExcelPivotCacheSources(ExcelPartRef workbook, OfficeHiddenDataCollector collector) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                OfficeXmlNode source = part.ReadPivotRoot().Child(spreadsheet, "cacheSource").Child(spreadsheet, "worksheetSource");
                string? relationshipId = source.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (relationshipId == null) continue;
                string? path = part.GetExternalRelationshipUri(relationshipId)?.OriginalString;
                if (path == null) continue;
                collector.Add(OfficeHiddenDataKinds.ExternalReferences, part.Uri.ToString(), "Pivot cache source workbook", path, null,
                    "The pivot table refreshes from this source; change its data source in Excel to remove the path.");
            }
        }
    }
}

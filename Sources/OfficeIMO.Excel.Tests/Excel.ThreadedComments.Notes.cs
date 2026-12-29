using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        /// <summary>Excel shows a thread only when its cell also has a note named after the thread, with a note shape.</summary>
        [Fact]
        public void ThreadedComments_KeepTheNoteExcelNeedsThroughEditsAndRemoval() {
            const string ownNote = "[Threaded comment] is how the old note began";
            using var created = new MemoryStream();
            string kept, removed;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                sheet.AddComment("A1", ownNote, "Robin Vale");
                Assert.True(sheet.RemoveThreadedComment(sheet.AddThreadedComment("A1", "On the same cell", "Kim Lund").Id));
                kept = sheet.AddThreadedComment("B2", "Is this final?", "Robin Vale").Id;
                sheet.ReplyToThreadedComment(kept, "Yes.", "Kim Lund");
                Assert.Equal("A1", Assert.Single(document.InspectComments().Comments).CellReference);
                document.Save(created);
            }
            AssertNotes(created, ("A1", null, ownNote), ("B2", kept, "Comment:\n    Is this final?\nReply:\n    Yes."));

            using var edited = new MemoryStream();
            created.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(created)) {
                ExcelSheet sheet = document["Review"];
                removed = sheet.AddThreadedComment("C3", "Drop this", "Kim Lund").Id;
                sheet.UpdateThreadedComment(new ExcelThreadedCommentUpdateOptions { Id = kept, Text = "Is it signed?" });
                document.Save(edited);
            }
            AssertNotes(edited, ("A1", null, ownNote), ("B2", kept, "Comment:\n    Is it signed?\nReply:\n    Yes."),
                ("C3", removed, "Comment:\n    Drop this"));

            using var cleaned = new MemoryStream();
            edited.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(edited)) {
                ExcelSheet sheet = document["Review"];
                Assert.Equal(1, sheet.RemoveThreadedCommentsAt("C3"));
                // The note behind the remaining thread is listed, as for files saved by Excel.
                Assert.Equal(new[] { "A1", "B2" }, sheet.GetComments().Select(note => note.CellReference));
                sheet.ClearComment("A1");
                document.Save(cleaned);
            }
            AssertNotes(cleaned, ("B2", kept, "Comment:\n    Is it signed?\nReply:\n    Yes."));
        }

        [Fact]
        public void AThreadCanBeAddedWhereTheUsualPrefixesHaveAnotherMeaning() {
            using var workbook = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                document.AddSheet("Review").AddComment("A1", "Own note", "Robin Vale");
                document.Save(workbook);
            }
            workbook.Position = 0;
            using (SpreadsheetDocument package = SpreadsheetDocument.Open(workbook, true)) {
                Comments comments = package.WorkbookPart!.WorksheetParts.Single().WorksheetCommentsPart!.Comments!;
                comments.AddNamespaceDeclaration("mc", "urn:first");
                comments.AddNamespaceDeclaration("xr", "urn:second");
            }

            using var saved = new MemoryStream();
            workbook.Position = 0;
            string thread;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                thread = document["Review"].AddThreadedComment("B2", "Is this final?", "Robin Vale").Id;
                document.Save(saved);
            }
            AssertNotes(saved, ("A1", null, "Own note"), ("B2", thread, "Comment:\n    Is this final?"));
        }

        [Fact]
        public void SortingMovesAThreadWithTheNoteBehindIt() {
            using var saved = new MemoryStream();
            string thread;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                string[] rows = { "Name", "Beta", "Alpha" };
                for (int row = 0; row < rows.Length; row++) sheet.Cell(row + 1, 1).Value(rows[row]);
                thread = sheet.AddThreadedComment("A2", "About Beta", "Robin Vale").Id;
                sheet.Range("A1:A3").SortByColumn(1, hasHeaderRow: true);
                Assert.Equal("A3", Assert.Single(sheet.GetThreadedComments()).CellReference);
                document.Save(saved);
            }
            AssertNotes(saved, ("A3", thread, "Comment:\n    About Beta"));
        }

        private static void AssertNotes(MemoryStream workbook, params (string Cell, string? Thread, string Ending)[] expected) {
            workbook.Position = 0;
            using SpreadsheetDocument package = SpreadsheetDocument.Open(workbook, false);
            WorksheetPart worksheet = Assert.Single(package.WorkbookPart!.WorksheetParts);
            Comments comments = worksheet.WorksheetCommentsPart!.Comments!;
            string[] authors = comments.Authors!.Elements<Author>().Select(author => author.Text).ToArray();
            Comment[] notes = comments.CommentList!.Elements<Comment>().OrderBy(note => note.Reference!.Value).ToArray();
            Assert.Equal(expected.Select(item => item.Cell), notes.Select(note => note.Reference!.Value!));
            for (int i = 0; i < expected.Length; i++) {
                Assert.EndsWith(expected[i].Ending, notes[i].CommentText!.InnerText, StringComparison.Ordinal);
                if (expected[i].Thread is not string thread) continue;
                Assert.Equal("tc=" + thread, authors[(int)notes[i].AuthorId!.Value]);
                Assert.Equal(thread, (string?)XElement.Parse(notes[i].OuterXml)
                    .Attribute(XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")));
            }
            using Stream drawing = Assert.Single(worksheet.VmlDrawingParts).GetStream();
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            string[] shapes = XElement.Load(drawing).Descendants(x + "ClientData")
                .Select(data => (char)('A' + (int)data.Element(x + "Column")!) + ((int)data.Element(x + "Row")! + 1).ToString())
                .OrderBy(cell => cell, StringComparer.Ordinal).ToArray();
            Assert.Equal(expected.Select(item => item.Cell), shapes);
        }
    }
}

using System.IO.Compression;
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

        /// <summary>A drawing that cannot be read may also hold buttons and pictures, so no edit may write a new one over it.</summary>
        [Theory]
        [InlineData("add note", false)]
        [InlineData("add note", true)]
        [InlineData("add thread", false)]
        [InlineData("add thread", true)]
        [InlineData("remove thread", false)]
        [InlineData("remove thread", true)]
        [InlineData("clear note", true)]
        [InlineData("clear range", true)]
        [InlineData("sort", true)]
        [InlineData("insert row", true)]
        [InlineData("insert column", true)]
        public void NoteEditsFailWithoutReplacingAnUnreadableDrawing(string edit, bool loaded) {
            const string unreadable = "<xml><button></xml>";
            using var workbook = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                string[] rows = { "Name", "Beta", "Alpha" };
                for (int row = 0; row < rows.Length; row++) sheet.Cell(row + 1, 1).Value(rows[row]);
                sheet.AddComment("A2", "Own note", "Robin Vale");
                sheet.AddThreadedComment("A3", "Is this final?", "Robin Vale");
                document.Save(workbook);
            }
            string drawing = ReplaceNoteDrawing(workbook, unreadable);

            using var saved = new MemoryStream();
            workbook.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                ExcelSheet sheet = document["Review"];
                if (loaded) sheet.Batch(_ => { });
                InvalidDataException error = Assert.Throws<InvalidDataException>(() => {
                    switch (edit) {
                        case "add note": sheet.AddComment("C5", "New note", "Kim Lund"); break;
                        case "add thread": sheet.AddThreadedComment("C5", "New thread", "Kim Lund"); break;
                        case "remove thread": sheet.RemoveThreadedCommentsAt("A3"); break;
                        case "clear note": sheet.ClearComment("A2"); break;
                        case "clear range": sheet.Range("A1:A3").Clear(); break;
                        case "sort": sheet.Range("A1:A3").SortByColumn(1, hasHeaderRow: true); break;
                        case "insert row": sheet.InsertRows(1); break;
                        case "insert column": sheet.InsertColumns(1); break;
                    }
                });
                Assert.Contains("worksheet 'Review' cannot be changed", error.Message);
                Assert.Equal("Beta", sheet.Cell(2, 1).GetValue<string>());
                document.Save(saved);
            }

            using (var package = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true)) {
                using var reader = new StreamReader(package.GetEntry(drawing)!.Open());
                Assert.Equal(unreadable, reader.ReadToEnd());
            }
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved.ToArray()));
            Assert.Equal(new[] { "A2", "A3" }, reopened["Review"].GetComments().Select(note => note.CellReference).OrderBy(cell => cell));
            Assert.Equal("A3", Assert.Single(reopened["Review"].GetThreadedComments()).CellReference);
        }

        [Fact]
        public void EditsThatLeaveNoteShapesAloneDoNotNeedTheDrawing() {
            const string unreadable = "<xml><button></xml>";
            using var workbook = new MemoryStream();
            string thread, beside, second;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                sheet.AddComment("A5", "Own note", "Robin Vale");
                beside = sheet.AddThreadedComment("A5", "Beside the note", "Robin Vale").Id;
                sheet.AddComment("A6", "Another note", "Robin Vale");
                thread = sheet.AddThreadedComment("A7", "Is this final?", "Robin Vale").Id;
                second = sheet.AddThreadedComment("A7", "Another thread", "Kim Lund").Id;
                document.Save(workbook);
            }
            string drawing = ReplaceNoteDrawing(workbook, unreadable);

            using var saved = new MemoryStream();
            workbook.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                ExcelSheet sheet = document["Review"];
                sheet.Batch(_ => { });
                sheet.ReplyToThreadedComment(thread, "Yes.", "Kim Lund");
                Assert.Equal(0, sheet.RemoveThreadedCommentsAt("A6"));
                Assert.True(sheet.RemoveThreadedComment(beside));
                Assert.True(sheet.RemoveThreadedComment(second));
                document.Save(saved);
            }

            using (var package = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true)) {
                using var reader = new StreamReader(package.GetEntry(drawing)!.Open());
                Assert.Equal(unreadable, reader.ReadToEnd());
            }
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved.ToArray()));
            Assert.Equal(new[] { "A5", "A6", "A7" }, reopened["Review"].GetComments().Select(note => note.CellReference).OrderBy(cell => cell));
            Assert.Equal(2, reopened["Review"].GetThreadedComments().Count);
        }

        [Fact]
        public void AReplyThatStaysWithoutItsThreadIsShownOnce() {
            using var workbook = new MemoryStream();
            string thread, reply;
            using (ExcelDocument created = ExcelDocument.Create()) {
                ExcelSheet review = created.AddSheet("Review");
                thread = review.AddThreadedComment("A1", "Question", "Robin Vale").Id;
                reply = review.ReplyToThreadedComment(thread, "Answer", "Kim Lund").Id;
                created.Save(workbook);
            }
            using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
                foreach (ZipArchiveEntry entry in package.Entries.Where(item => item.FullName.IndexOf("comments", StringComparison.OrdinalIgnoreCase) >= 0
                    && item.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToArray()) {
                    using Stream part = entry.Open();
                    XDocument xml = XDocument.Load(part);
                    if (entry.FullName.IndexOf("threaded", StringComparison.OrdinalIgnoreCase) >= 0) xml.Root!.Elements().Single(message => message.Value == "Question").Remove();
                    else xml = XDocument.Parse(xml.ToString(SaveOptions.DisableFormatting).Replace(thread, reply));
                    part.SetLength(0);
                    xml.Save(part);
                }
            }
            workbook.Position = 0;
            using ExcelDocument document = ExcelDocument.Load(workbook);
            ExcelSheet sheet = document["Review"];

            Assert.Contains(sheet.GetComments(), note => note.Author == "tc=" + reply);
            Assert.Empty(sheet.GetNotesOutsideThreads());
            Assert.Equal("Kim Lund: Answer", Assert.Single(sheet.Range("A1:F20").CreateVisualSnapshot(
                new ExcelImageExportOptions { Content = ExcelImageExportContent.Default | ExcelImageExportContent.CommentBodies }).CommentBodies).Text);
        }

        /// <summary>A note whose thread is gone holds the only copy of its text.</summary>
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ANoteLeftBehindByAMissingThreadIsAnOrdinaryNote(bool loaded) {
            using var workbook = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                sheet.ReplyToThreadedComment(sheet.AddThreadedComment("A1", "Lost question", "Robin Vale").Id, "Orphaned answer", "Kim Lund");
                sheet.AddComment("A2", "Editorial note", "tc=Editorial");
                sheet.AddThreadedComment("A2", "Beside the note", "Kim Lund");
                document.Save(workbook);
            }
            using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = Assert.Single(package.Entries, item => item.FullName.StartsWith("xl/threadedcomments/threadedcomment", StringComparison.OrdinalIgnoreCase));
                using Stream part = entry.Open();
                XDocument threads = XDocument.Load(part);
                threads.Root!.Elements().Single(message => message.Value == "Lost question").Remove();
                part.SetLength(0);
                threads.Save(part);
            }

            using var saved = new MemoryStream();
            workbook.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                ExcelSheet sheet = document["Review"];
                if (loaded) sheet.Batch(_ => { });
                Assert.Equal(new[] { "A1", "A2" }, sheet.GetNotesOutsideThreads().Select(note => note.CellReference));
                Assert.True(sheet.RemoveThreadedComment(sheet.AddThreadedComment("A1", "New thread", "Robin Vale").Id));
                sheet.AddThreadedComment("A1", "Newer thread", "Robin Vale");
                Assert.Contains("Lost question", sheet.GetComments().Single(note => note.CellReference == "A1").Text);
                IReadOnlyList<ExcelVisualCommentBody> callouts = sheet.Range("A1:F20").CreateVisualSnapshot(
                    new ExcelImageExportOptions { Content = ExcelImageExportContent.Default | ExcelImageExportContent.CommentBodies }).CommentBodies;
                Assert.Equal(2, callouts.Count);
                Assert.Contains("Lost question", callouts[0].Text);
                Assert.Contains("Newer thread", callouts[0].Text);
                Assert.Contains("Editorial note", callouts[1].Text);
                Assert.Contains("Beside the note", callouts[1].Text);
                Assert.Equal("Editorial note", sheet.GetComments().Single(note => note.CellReference == "A2").Text);
                document.Save(saved);
            }

            using ExcelDocument cleaned = ExcelDocument.Load(new MemoryStream(saved.ToArray()));
            cleaned.RemoveHiddenData(new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKinds.Comments });
            using var result = new ZipArchive(new MemoryStream(cleaned.ToBytes()));
            foreach (ZipArchiveEntry entry in result.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal))) {
                using var reader = new StreamReader(entry.Open());
                string text = reader.ReadToEnd();
                foreach (string words in new[] { "Lost question", "Orphaned answer", "Editorial note", "Newer thread", "Beside the note" }) Assert.DoesNotContain(words, text);
            }
        }

        /// <summary>Excel removes every note and thread of a sheet when one note has no shape.</summary>
        [Theory]
        [InlineData("NT", false)]
        [InlineData("TN", false)]
        [InlineData("TNT", false)]
        [InlineData("TNT", true)]
        [InlineData("NTN", false)]
        [InlineData("NTN", true)]
        public void EveryNoteHasItsShapeInAnyOrderOfNotesAndThreads(string order, bool loaded) {
            void Add(ExcelSheet sheet, char kind, string cell) {
                if (kind == 'T') sheet.AddThreadedComment(cell, kind + cell, "Robin Vale");
                else sheet.AddComment(cell, kind + cell, "Kim Lund");
            }
            var expected = order.Select((kind, index) => (Cell: "A" + (index + 1), Thread: (string?)null, Ending: kind + "A" + (index + 1))).ToList();
            using var created = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                foreach (var item in expected) Add(sheet, item.Ending[0], item.Cell);
                document.Save(created);
            }
            AssertNotes(created, expected.ToArray());

            using var edited = new MemoryStream();
            created.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(created)) {
                ExcelSheet sheet = document["Review"];
                if (loaded) sheet.Batch(_ => { });
                foreach (char kind in "TNT") {
                    string cell = "A" + (expected.Count + 1);
                    Add(sheet, kind, cell);
                    expected.Add((cell, null, kind + cell));
                }
                int note = expected.FindIndex(item => item.Ending[0] == 'N');
                sheet.UpdateComments(new ExcelCommentFilter { A1Range = expected[note].Cell }, "Changed");
                expected[note] = (expected[note].Cell, null, "Changed");
                sheet.ClearComment(expected[order.Length + 1].Cell);
                expected.RemoveAt(order.Length + 1);
                document.Save(edited);
            }
            AssertNotes(edited, expected.ToArray());
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void SavingAddsTheNoteShapesEarlierVersionsLeftOut(bool withoutDrawing, bool loaded) {
            using var workbook = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Review");
                sheet.AddComment("A1", "First", "Kim Lund");
                sheet.AddThreadedComment("B2", "Second", "Robin Vale");
                document.Save(workbook);
            }
            using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry drawing = Assert.Single(package.Entries, item => item.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase));
                if (withoutDrawing) {
                    drawing.Delete();
                    EditEntry(package, "xl/worksheets/sheet", xml => xml.Root!.Elements().Single(item => item.Name.LocalName == "legacyDrawing").Remove());
                    EditEntry(package, "xl/worksheets/_rels/sheet", xml => xml.Root!.Elements().Single(item => ((string)item.Attribute("Type")!).EndsWith("/vmlDrawing", StringComparison.Ordinal)).Remove());
                } else {
                    EditEntry(package, drawing.FullName, xml => xml.Root!.Elements().First(item => item.Name.LocalName == "shape").Remove());
                }
            }

            using var saved = new MemoryStream();
            workbook.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                if (loaded) document["Review"].Batch(_ => { });
                document.Save(saved);
            }
            AssertNotes(saved, ("A1", null, "First"), ("B2", null, "Second"));
        }

        private static void EditEntry(ZipArchive package, string start, Action<XDocument> edit) {
            using Stream part = Assert.Single(package.Entries, item => item.FullName.StartsWith(start, StringComparison.OrdinalIgnoreCase)).Open();
            XDocument xml = XDocument.Load(part);
            edit(xml);
            part.SetLength(0);
            xml.Save(part);
        }

        private static string ReplaceNoteDrawing(MemoryStream workbook, string markup) {
            using var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true);
            ZipArchiveEntry entry = Assert.Single(package.Entries, item => item.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase));
            using Stream part = entry.Open();
            part.SetLength(0);
            using var writer = new StreamWriter(part);
            writer.Write(markup);
            return entry.FullName;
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

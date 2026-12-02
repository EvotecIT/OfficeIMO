using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void DuplicateLegacyComments_DoNotCrashStructuralRowRemapping() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            authored.Cell(3, 1).SetValue("Value");
            authored.SetComment(3, 1, "Duplicate", author: "Tester");
            using ExcelDocument document = ReloadWithDuplicateComment(created);
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(2);

            string[] references = sheet.SdkWorksheetPart().WorksheetCommentsPart!
                .Comments!.CommentList!.Elements<Comment>()
                .Select(comment => comment.Reference!.Value!)
                .ToArray();
            Assert.Equal(new[] { "A4", "A4" }, references);
            Assert.True(sheet.HasComment(4, 1));
        }

        [Fact]
        public void DuplicateLegacyComments_DoNotCrashSortedRowRemapping() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            authored.Cell(1, 1).SetValue("Name");
            authored.Cell(1, 2).SetValue("Score");
            authored.Cell(2, 1).SetValue("High");
            authored.Cell(2, 2).SetValue(10D);
            authored.Cell(3, 1).SetValue("Low");
            authored.Cell(3, 2).SetValue(1D);
            authored.SetComment(2, 1, "Duplicate", author: "Tester");
            using ExcelDocument document = ReloadWithDuplicateComment(created);
            ExcelSheet sheet = document["Data"];

            sheet.Range("A1:B3").SortByColumn(columnOffset: 2,
                ascending: true,
                hasHeader: true);

            string[] references = sheet.SdkWorksheetPart().WorksheetCommentsPart!
                .Comments!.CommentList!.Elements<Comment>()
                .Select(comment => comment.Reference!.Value!)
                .ToArray();
            Assert.Equal(new[] { "A3", "A3" }, references);
            Assert.True(sheet.HasComment(3, 1));
        }

        /// <summary>Saves the workbook, duplicates its only legacy comment with the SDK and loads the result.</summary>
        private static ExcelDocument ReloadWithDuplicateComment(ExcelDocument document) =>
            SdkPackageSnapshot.EditAndLoad(document, package => {
                CommentList comments = package.WorkbookPart!.WorksheetParts.Single().WorksheetCommentsPart!
                    .Comments!.CommentList!;
                Comment original = comments.Elements<Comment>().Single();
                comments.Append((Comment)original.CloneNode(true));
            });
    }
}

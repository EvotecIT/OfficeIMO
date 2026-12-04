using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("cell")]
        [InlineData("range")]
        [InlineData("newline")]
        [InlineData("richtext")]
        public void BulkMutation_wrapping_preserves_distinct_alignment_and_format_flags(string route) {
            using var stream = new MemoryStream();
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Alignment");
            sourceSheet.Cell(1, 1).SetValue("First");
            sourceSheet.Cell(2, 1).SetValue("Second");
            sourceSheet.Cell(1, 1).SetBold();
            uint boldStyleIndex = sourceSheet.TryGetExistingCell(1, 1)!.StyleIndex!.Value;
            var expected = new List<CellFormat>();
            var styleIndexes = new List<uint>();
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Stylesheet styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                for (int index = 0; index < 2; index++) {
                    var format = (CellFormat)styles.CellFormats!.Elements<CellFormat>().ElementAt((int)boldStyleIndex).CloneNode(true);
                    format.ApplyProtection = true;
                    format.Protection = new Protection { Locked = false };
                    format.Alignment = new Alignment {
                        Horizontal = index == 0 ? HorizontalAlignmentValues.Center : HorizontalAlignmentValues.Right,
                        Vertical = VerticalAlignmentValues.Top,
                        TextRotation = 25U,
                        Indent = 2U
                    };
                    styleIndexes.Add((uint)styles.CellFormats.Count());
                    styles.CellFormats.Append(format);
                    styles.CellFormats.Count = (uint)styles.CellFormats.Count();
                    var wrapped = (CellFormat)format.CloneNode(true);
                    wrapped.Alignment!.WrapText = true;
                    wrapped.ApplyAlignment = true;
                    expected.Add(wrapped);
                }
            });
            ExcelSheet sheet = document.Sheets[0];
            ExcelGridCell[] cells = { sheet.TryGetExistingCell(1, 1)!, sheet.TryGetExistingCell(2, 1)! };
            for (int index = 0; index < cells.Length; index++) cells[index].StyleIndex = styleIndexes[index];

            sheet.Batch(target => {
                if (route == "range") target.Range(1, 1, 2, 1).SetWrapText();
                else for (int row = 1; row <= 2; row++) {
                    if (route == "newline") target.Cell(row, 1).SetValue("First\nSecond");
                    else if (route == "richtext") target.Cell(row, 1).SetRichText(new ExcelRichTextRun("First"), new ExcelRichTextRun("\nSecond"));
                    else target.Cell(row, 1).SetWrapText();
                }
            });
            document.Save(stream, new ExcelSaveOptions { ValidateOpenXml = true });

            using var package = SpreadsheetDocument.Open(stream, false);
            CellFormat[] savedFormats = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().ToArray();
            Cell[] savedCells = package.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<Cell>().ToArray();
            for (int index = 0; index < savedCells.Length; index++) {
                Assert.Equal(expected[index].OuterXml, savedFormats[(int)savedCells[index].StyleIndex!.Value].OuterXml);
            }
        }

        [Fact]
        public void BulkMutation_nested_cross_sheet_styles_save_once_and_survive_a_callback_failure() {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            document.AddSheet("First").Cell(1, 1).SetValue("Original");
            document.AddSheet("Second").Cell(1, 1).SetValue("Other");
            document.Save(stream);
            ExcelSheet first = document.Sheets[0];
            ExcelSheet second = document.Sheets[1];
            first.Cell(1, 1).SetBold();
            Func<int> saves = TrackPartSaves(document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.WorkbookStyles));
            Assert.Throws<InvalidOperationException>(() => first.Batch(target => {
                target.Cell(1, 1).SetValue("Changed");
                second.Batch(other => {
                    other.Cell(1, 1).SetBold();
                    other.Range(1, 1, 1, 1).SetWrapText();
                });
                throw new InvalidOperationException("Callback failed after editing");
            }));
            // The nested batches keep their style edits in the workbook's stylesheet; the document save writes the styles part.
            Assert.Equal(0, saves());
            document.Save(stream);
            using var reopened = ExcelDocument.Load(stream);
            Assert.Equal("Changed", reopened.Sheets[0].Cell(1, 1).GetValue<string>());
            Assert.True(reopened.Sheets[1].Cell(1, 1).GetStyle().Bold);
            Assert.True(reopened.Sheets[1].Cell(1, 1).GetStyle().WrapText);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void BulkMutation_comments_tables_and_formulas_defer_parts_and_preserve_saved_content(bool sheetCaching) {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(stream)) {
                document.SheetCachingEnabled = sheetCaching;
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Name");
                sheet.Cell(1, 2).SetValue("Value");
                sheet.Cell(2, 1).SetValue("First");
                sheet.Cell(2, 2).SetValue(7);
                Func<int> worksheetSaves = TrackPartSaves(sheet.WorksheetPart);
                sheet.AddTable("A1:B2", true, "ReportTable", ExcelTableStyle.TableStyleMedium2);
                Func<int> tableSaves = TrackPartSaves(Assert.Single(sheet.WorksheetPart.PartsOfKind(ExcelPartKind.Table)));
                sheet.SetTableStyle("ReportTable", ExcelTableStyle.TableStyleMedium4);
                sheet.SetTableStyle("ReportTable", ExcelTableStyle.TableStyleMedium9);
                sheet.Cell(3, 2).SetFormula("SUM(B2:B2)");
                sheet.SetComment(2, 1, "First comment");
                Func<int> commentSaves = TrackPartSaves(sheet.WorksheetPart.FirstPartOfKind(ExcelPartKind.WorksheetComments));
                sheet.SetComment(2, 1, "Replacement");
                sheet.SetComment(3, 1, "Removed");
                sheet.ClearComment(3, 1);
                Assert.Equal(0, worksheetSaves());
                Assert.Equal(0, tableSaves());
                Assert.Equal(0, commentSaves());
                document.Save(stream, new ExcelSaveOptions { DisableFastPackageWriter = true, ValidateOpenXml = true });
            }
            using (var package = SpreadsheetDocument.Open(stream, false)) {
                WorksheetPart part = package.WorkbookPart!.WorksheetParts.Single();
                Assert.Equal("TableStyleMedium9", part.TableDefinitionParts.Single().Table!.TableStyleInfo!.Name!.Value);
                Assert.Equal("SUM(B2:B2)", part.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference == "B3").CellFormula!.Text);
                Assert.Equal("Replacement", part.WorksheetCommentsPart!.Comments!.CommentList!.Elements<Comment>().Single().InnerText);
                string vmlId = part.Worksheet.GetFirstChild<LegacyDrawing>()!.Id!.Value!;
                using Stream vml = part.GetPartById(vmlId).GetStream();
                XDocument drawing = XDocument.Load(vml);
                XNamespace excel = "urn:schemas-microsoft-com:office:excel";
                Assert.Equal("1", drawing.Descendants(excel + "Row").Single().Value);
                Assert.Empty(new OpenXmlValidator().Validate(package));
            }
            using var reopened = ExcelDocument.Load(stream);
            Assert.Equal("Replacement", reopened.Sheets[0].GetComments().Single().Text);
            reopened.Sheets[0].ClearComment(2, 1);
            reopened.Sheets[0].SetComment(4, 1, "New part");
            reopened.Sheets[0].ClearComment(4, 1);
            reopened.Save(stream);
            using var cleared = SpreadsheetDocument.Open(stream, false);
            Assert.Null(cleared.WorkbookPart!.WorksheetParts.Single().WorksheetCommentsPart);
            Assert.Null(cleared.WorkbookPart.WorksheetParts.Single().Worksheet.GetFirstChild<LegacyDrawing>());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task BulkMutation_validated_fast_save_checks_encoded_output_before_destination_changes(bool asynchronous) {
            using var source = new MemoryStream();
            using var document = ExcelDocument.Create(source);
            OfficeIMO.Tests.ExcelPackageWriterFixtures.WithoutOptionalTheme(document);
            ExcelSheet sheet = document.AddSheet("Validated");
            sheet.Cell(1, 1).SetValue("First");
            using var valid = new MemoryStream();
            var options = new ExcelSaveOptions { ValidateOpenXml = true };
            if (asynchronous) await document.SaveAsync(valid, options: options);
            else document.Save(valid, options);
            Assert.Equal(ExcelSavePackageWriter.SimplePackage, document.LastSaveDiagnostics.Writer);
            using (var package = SpreadsheetDocument.Open(valid, false)) Assert.Empty(new OpenXmlValidator().Validate(package));

            // A font cannot be a child of a cell format. Validate the fixture before testing destination safety.
            sheet.Cell(2, 1).SetValue("Invalid");
            sheet.Cell(2, 1).SetBold();
            using ExcelDocument invalid = SdkPackageSnapshot.EditAndLoad(document, package =>
                package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().Last()
                    .Append(new DocumentFormat.OpenXml.Spreadsheet.Font()));
            using (SdkPackageSnapshot invalidPackage = SdkPackageSnapshot.Open(invalid)) {
                Assert.NotEmpty(new OpenXmlValidator().Validate(invalidPackage.Document));
            }
            byte[] original = { 1, 2, 3, 4, 5 };
            using var destination = new MemoryStream();
            destination.Write(original, 0, original.Length);
            destination.Position = 2;
            if (asynchronous) await Assert.ThrowsAsync<InvalidOperationException>(() => invalid.SaveAsync(destination, options: options));
            else Assert.Throws<InvalidOperationException>(() => invalid.Save(destination, options));
            Assert.Equal(original, destination.ToArray());
            Assert.Equal(2, destination.Position);
        }

        [Fact]
        public void BulkMutation_rollback_preserves_pending_comment_payloads_and_discards_failed_edits() {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Rollback");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.SetComment(1, 1, "Before transaction");
            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTransactionalMutation(_ => {
                sheet.SetComment(1, 1, "Failed replacement");
                sheet.SetComment(2, 1, "Failed addition");
                throw new InvalidOperationException("Rollback");
            }, 2, new ExcelMutationPlanOptions(), default));
            document.Save(stream, new ExcelSaveOptions { ValidateOpenXml = true });
            using var package = SpreadsheetDocument.Open(stream, false);
            WorksheetPart part = package.WorkbookPart!.WorksheetParts.Single();
            Assert.Equal("Before transaction", part.WorksheetCommentsPart!.Comments!.CommentList!.Elements<Comment>().Single().InnerText);
            using Stream vml = part.GetPartById(part.Worksheet.GetFirstChild<LegacyDrawing>()!.Id!.Value!).GetStream();
            XNamespace excel = "urn:schemas-microsoft-com:office:excel";
            Assert.Equal("0", XDocument.Load(vml).Descendants(excel + "Row").Single().Value);
        }

        [Theory]
        [InlineData("single")]
        [InlineData("batch")]
        [InlineData("converter")]
        public void BulkMutation_number_format_ids_follow_imported_ids_in_every_style_scope(string scope) {
            using var stream = new MemoryStream();
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Number formats");
            sourceSheet.Cell(1, 1).SetValue(12);
            sourceSheet.Cell(1, 1).SetBold();
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats =
                    new NumberingFormats(new NumberingFormat { NumberFormatId = 57U, FormatCode = "0.0" }));
            ExcelSheet sheet = document.Sheets[0];
            void Format() => sheet.Cell(1, 1).SetNumberFormat("0.000");
            if (scope == "batch") sheet.Batch(_ => Format());
            else if (scope == "converter") { using (sheet.BeginStyleBatch()) Format(); }
            else Format();
            Assert.Equal(58U, document.SdkWorkbookPart().WorkbookStylesPart!.Stylesheet!.NumberingFormats!
                .Elements<NumberingFormat>().Last().NumberFormatId!.Value);
            document.Save(stream);
            using var package = SpreadsheetDocument.Open(stream, false);
            Assert.Equal(58U, package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.Elements<NumberingFormat>().Last().NumberFormatId!.Value);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void BulkMutation_named_style_redefinition_invalidates_cached_base_formats_and_derivations(bool nested) {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Named style");
            ExcelSheet other = document.AddSheet("Other");
            sheet.Cell(1, 1).SetBold();
            sheet.Cell(1, 2).SetItalic();
            sheet.DefineNamedStyle("Input", 1, 1);
            sheet.ApplyNamedStyle("Input", "A2:A3");
            sheet.Batch(target => {
                target.Cell(2, 1).SetWrapText();
                if (nested) other.Batch(_ => target.DefineNamedStyle("Input", 1, 2));
                else target.DefineNamedStyle("Input", 1, 2);
                target.Cell(3, 1).SetWrapText();
            });
            document.Save(stream);
            using var reopened = ExcelDocument.Load(stream);
            ExcelCellStyleInfo applied = reopened.Sheets[0].Cell(3, 1).GetStyle();
            Assert.True(applied.Italic);
            Assert.False(applied.Bold);
            Assert.True(applied.WrapText);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void BulkMutation_successive_imported_xlsb_formula_edits_mark_the_workbook_dirty(bool sheetCaching) {
            using var seedStream = new MemoryStream();
            using (var seed = ExcelDocument.Create(new MemoryStream())) {
                seed.AddSheet("Native").Cell(1, 1).SetValue(1);
                seed.Save(seedStream, ExcelFileFormat.Xlsb);
            }
            using var document = ExcelDocument.Load(seedStream);
            document.SheetCachingEnabled = sheetCaching;
            using var first = new MemoryStream();
            document.Sheets.Single().Cell(1, 1).SetFormula("SUM(1,2)");
            document.Save(first, ExcelFileFormat.Xlsb);
            using var second = new MemoryStream();
            document.Sheets.Single().Cell(1, 1).SetFormula("SUM(3,4)");
            document.Save(second, ExcelFileFormat.Xlsb);
            using var reopened = ExcelDocument.Load(second);
            Assert.Equal("SUM(3,4)", reopened.Sheets.Single().GetFormulaText(1, 1));
        }

        [Fact]
        public void BulkMutation_native_xls_and_structural_planning_observe_pending_comment_drawings_inside_batch() {
            using var native = new MemoryStream();
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = document.AddSheet("Native comments");
                sheet.Batch(target => {
                    target.Cell(1, 1).SetValue("Move with note");
                    target.SetComment(1, 1, "Pending note");
                    target.InsertRows(1);
                    document.Save(native, ExcelFileFormat.Xls);
                });
            }
            using var reopened = ExcelDocument.Load(native);
            Assert.True(reopened.Sheets.Single().HasComment(2, 1));
            Assert.Equal("Pending note", reopened.Sheets.Single().GetComments().Single().Text);
        }

        [Theory]
        [InlineData("name")]
        [InlineData("id")]
        public void BulkMutation_validated_save_rejects_missing_required_sheet_metadata_without_replacing_destination(string missing) {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("Invalid").Cell(1, 1).SetValue("Value");
            Assert.True(document.Sheets.Single().SheetEntryMarkup.RemoveAttribute(missing == "name" ? "name" : "sheetId"));
            using var destination = new MemoryStream();
            byte[] original = { 7, 8, 9 };
            destination.Write(original, 0, original.Length);
            Assert.Throws<InvalidOperationException>(() => document.Save(destination, new ExcelSaveOptions { ValidateOpenXml = true }));
            Assert.Equal(original, destination.ToArray());
        }
    }
}

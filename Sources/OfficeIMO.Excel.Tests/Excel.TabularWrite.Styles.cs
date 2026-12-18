using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using System.Data;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class ExcelTabularStyleTests {
        private static readonly DateTime When = new DateTime(2026, 10, 8, 6, 0, 0);
        private static readonly string[] Headers = { "Name", "Amount", "When", "Blank" };

        private static ExcelWriterOptions Options(bool sharedStrings = false, bool references = true) => new() {
            RequireStreaming = true, SharedStrings = sharedStrings, IncludeCellReferences = references,
            DateSystem = ExcelDateSystem.NineteenFour,
            Styles = new Dictionary<string, ExcelStyleDefinition> {
                ["Emphasis"] = new() { Bold = true, FontFamily = "Arial", FontSize = global::OfficeIMO.OfficeLength.Points(14),
                    Color = OfficeColor.Red, BackgroundColor = OfficeColor.Yellow, WrapText = true,
                    HorizontalAlignment = ExcelHorizontalAlignment.Center, VerticalAlignment = ExcelVerticalAlignment.Top },
                ["Amount"] = new() { Italic = true, NumberFormat = "0.00" },
                ["Plain"] = new()
            },
            DefaultRowStyle = "Emphasis", ColumnStyles = new Dictionary<int, string> { [2] = "Amount" }
        };

        private static ExcelWriterOptions SingleColumnOptions(bool shared = false) {
            var options = Options(shared);
            options.ColumnStyles = null;
            return options;
        }

        [Fact]
        public void DeclaredStylesShareFontFillAndBorderWhileKeepingTheirOwnNumberFormats() {
            using var output = new MemoryStream();
            var border = new ExcelBorderLine(ExcelBorderStyle.Thin, OfficeColor.Blue);
            var options = new ExcelWriterOptions {
                RequireStreaming = true,
                Styles = new Dictionary<string, ExcelStyleDefinition> {
                    ["Short"] = new() { Bold = true, UnderlineStyle = OfficeTextDecorationStyle.None, BackgroundColor = OfficeColor.Yellow, NumberFormat = "0.0",
                        BottomBorder = border, Indent = 2, Locked = false },
                    ["Long"] = new() { Bold = true, BackgroundColor = OfficeColor.Yellow, NumberFormat = "0.000", BottomBorder = border }
                },
                LeaveOpen = true
            };
            using (var writer = ExcelDocument.CreateWriter(output, options)) {
                writer.WriteTable("Data", new[] { 12.5 }, new[] { "Short", "Long" }, (row, value) => {
                    row.NextCellStyle("Short").Write(value);
                    row.NextCellStyle("Long").Write(value);
                });
            }

            output.Position = 0;
            using ExcelDocument reopened = ExcelDocument.Load(output);
            ExcelSheet sheet = reopened["Data"];
            ExcelCellStyleInfo shortStyle = sheet.Cell(2, 1).GetStyle();
            ExcelCellStyleInfo longStyle = sheet.Cell(2, 2).GetStyle();
            Assert.True(shortStyle.Bold);
            Assert.True(longStyle.Bold);
            Assert.Equal("0.0", shortStyle.NumberFormatCode);
            Assert.Equal("0.000", longStyle.NumberFormatCode);
            Stylesheet styles = reopened.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            Assert.Equal(2U, styles.Fonts!.Count!.Value);
            Assert.Equal(Format(styles, shortStyle.StyleIndex).FontId!.Value, Format(styles, longStyle.StyleIndex).FontId!.Value);
            Assert.Equal("FFFFFF00", shortStyle.FillColorArgb);
            Assert.Equal("FFFFFF00", longStyle.FillColorArgb);
            Assert.Equal(3U, styles.Fills!.Count!.Value);
            Assert.Equal(Format(styles, shortStyle.StyleIndex).FillId!.Value, Format(styles, longStyle.StyleIndex).FillId!.Value);
            Assert.Equal("FF0000FF", shortStyle.Border!.Bottom!.ColorArgb);
            Assert.Equal(Format(styles, shortStyle.StyleIndex).BorderId!.Value, Format(styles, longStyle.StyleIndex).BorderId!.Value);
            Assert.Equal(2U, styles.Borders!.Count!.Value);
            Assert.Equal(2U, shortStyle.Indent);
            Assert.False(shortStyle.Locked);
            Assert.True(longStyle.Locked);
            Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(styles));
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        public async Task DeclaredDefaultsAndExplicitCellsKeepWholeStylePrecedenceInSyncAndAsync(bool shared, bool references) {
            var options = Options(shared, references);
            using var sync = new MemoryStream();
            using var asyncOutput = new MemoryStream();
            void Write(ExcelDocument.ExcelTabularRowWriter row, int value) {
                if (value == 2) row.RowStyle(null);
                row.Write("β & <text>");
                row.Write(12.5);
                if (value == 2) row.NextCellStyle("Amount");
                row.Write(When);
                if (value == 1) row.NextCellStyle("Plain").WriteBlank();
                else row.Write((string?)null);
            }
            var destination1 = sync;

            var writeOptions1 = options ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions1 = writeOptions1.Clone();
            writeOptions1.LeaveOpen = true;
            using (var workbookWriter1 = ExcelDocument.CreateWriter(destination1, writeOptions1)) {
                workbookWriter1.WriteTable(writeOptions1.SheetName, new[] { 1, 2 }, Headers, Write);
            }

            if (destination1.CanSeek)
                destination1.Position = 0;
            async IAsyncEnumerable<int> Rows() { yield return 1; await Task.CompletedTask; yield return 2; }
            var destination2 = asyncOutput;

            var writeOptions2 = options ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions2 = writeOptions2.Clone();
            writeOptions2.LeaveOpen = true;
            using (var workbookWriter2 = ExcelDocument.CreateWriter(destination2, writeOptions2)) {
                await workbookWriter2.WriteTableAsync(writeOptions2.SheetName, Rows(), Headers, Write);
            }

            if (destination2.CanSeek)
                destination2.Position = 0;

            using var package = SpreadsheetDocument.Open(sync, false);
            using var asyncPackage = SpreadsheetDocument.Open(asyncOutput, false);
            var styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet;
            Assert.Equal(styles.OuterXml, asyncPackage.WorkbookPart!.WorkbookStylesPart!.Stylesheet.OuterXml);
            var worksheet = package.WorkbookPart.WorksheetParts.Single().Worksheet;
            Assert.Equal(worksheet.GetFirstChild<SheetData>()!.OuterXml,
                asyncPackage.WorkbookPart.WorksheetParts.Single().Worksheet.GetFirstChild<SheetData>()!.OuterXml);
            Assert.Empty(new OpenXmlValidator().Validate(package));
            Row[] rows = worksheet.Descendants<Row>().ToArray();
            Assert.Null(rows[0].StyleIndex);
            Assert.True(rows[1].CustomFormat!.Value);
            Assert.True(Font(styles, rows[1].StyleIndex!.Value).Bold != null);
            Assert.Null(rows[2].StyleIndex);
            Column column = Assert.Single(worksheet.Descendants<Column>());
            Assert.Equal(2U, column.Min!.Value);
            Assert.Equal(2U, column.Max!.Value);
            Assert.Equal(8.43, column.Width!.Value);
            Assert.Null(column.CustomWidth);
            Assert.NotNull(Font(styles, column.Style!.Value).Italic);
            Cell[] first = rows[1].Elements<Cell>().ToArray();
            Assert.Equal(rows[1].StyleIndex!.Value, first[0].StyleIndex!.Value);
            Assert.Equal(rows[1].StyleIndex!.Value, first[1].StyleIndex!.Value);
            Assert.NotNull(Font(styles, first[2].StyleIndex!.Value).Bold);
            Assert.Equal(164U, Format(styles, first[2].StyleIndex!.Value).NumberFormatId!.Value);
            Assert.Null(first[3].DataType);
            Assert.Null(first[3].CellValue);
            Assert.Null(Font(styles, first[3].StyleIndex!.Value).Bold);
            Cell[] second = rows[2].Elements<Cell>().ToArray();
            Assert.Equal(column.Style!.Value, second[1].StyleIndex!.Value);
            Assert.Equal(column.Style!.Value, second[2].StyleIndex!.Value);
            Assert.Equal(CellValues.String, second[3].DataType!.Value);
            Assert.Equal(shared, package.WorkbookPart.SharedStringTablePart != null);
            using var loaded = ExcelDocument.Load(new MemoryStream(sync.ToArray()));
            Assert.Equal(new[] { "Amount", "Emphasis", "Normal", "Plain" }, loaded.GetNamedStyles().Select(style => style.Name).OrderBy(name => name));
            using var reader = ExcelDocument.OpenReader(sync.ToArray());
            Assert.True(reader.Read());
            Assert.Equal("β & <text>", reader.GetString(0));
            Assert.Equal(12.5, reader.GetDouble(1));
            Assert.Equal(When, reader.GetDateTime(2));
            Assert.True(reader.IsDBNull(3));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void TemporalVariantsRetainVisualStyleAndHonorCellValueFormats(bool cellValueFormats) {
            var options = Options();
            options.CellValueNumberFormats = cellValueFormats;
            using var output = new MemoryStream();
            var destination3 = output;

            var writeOptions3 = options ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions3 = writeOptions3.Clone();
            writeOptions3.LeaveOpen = true;
            using (var workbookWriter3 = ExcelDocument.CreateWriter(destination3, writeOptions3)) {
                workbookWriter3.WriteTable(writeOptions3.SheetName, new[] { 1 }, new[] { "Date", "Duration", "Explicit" }, (row, _) => row.Write(When).Write(TimeSpan.FromHours(30)).NextCellStyle("Amount").Write(When));
            }

            if (destination3.CanSeek)
                destination3.Position = 0;
            using var package = SpreadsheetDocument.Open(output, false);
            Stylesheet styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet;
            Cell[] cells = package.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<Row>().Last().Elements<Cell>().ToArray();
            Assert.Equal(cellValueFormats ? 14U : 164U, Format(styles, cells[0].StyleIndex!.Value).NumberFormatId!.Value);
            Assert.Equal(cellValueFormats ? 46U : 165U, Format(styles, cells[1].StyleIndex!.Value).NumberFormatId!.Value);
            Assert.All(cells.Take(2), cell => Assert.NotNull(Font(styles, cell.StyleIndex!.Value).Bold));
            Assert.NotNull(Font(styles, cells[2].StyleIndex!.Value).Italic);
            Assert.Null(Font(styles, cells[2].StyleIndex!.Value).Bold);
            Assert.NotEqual(cellValueFormats ? 14U : 164U, Format(styles, cells[2].StyleIndex!.Value).NumberFormatId!.Value);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        public void DataReaderDefaultsApplyToStreamingAndMaterializedOutputIncludingMissingFields(bool shared, bool references) {
            var table = new DataTable();
            table.Columns.Add("Name", typeof(string)); table.Columns.Add("Amount", typeof(double));
            table.Columns.Add("When", typeof(DateTime)); table.Columns.Add("Blank", typeof(string));
            table.Rows.Add("A", 4.5, When, DBNull.Value);
            table.Rows.Add(string.Empty, 0, DBNull.Value, string.Empty);
            var options = Options(shared, references);
            options.RequireStreaming = !shared;
            using var source = table.CreateDataReader();
            using var output = new MemoryStream();
            ExcelDataSetImportResult result;

            var destination4 = output;

            var writeOptions4 = options ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions4 = writeOptions4.Clone();
            writeOptions4.LeaveOpen = true;
            using (var workbookWriter4 = ExcelDocument.CreateWriter(destination4, writeOptions4)) {
                result = workbookWriter4.WriteTable(writeOptions4.SheetName, source);
            }

            if (destination4.CanSeek)
                destination4.Position = 0;
            Assert.Equal(2, result.RowCount);
            Assert.False(source.IsClosed);
            using var package = SpreadsheetDocument.Open(output, false);
            Row[] rows = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Row>().ToArray();
            Assert.All(rows.Skip(1), row => Assert.True(row.CustomFormat!.Value));
            Assert.Null(rows[1].Elements<Cell>().Last().DataType);
            Assert.NotNull(rows[2].Elements<Cell>().Last().DataType);
            Assert.Empty(new OpenXmlValidator().Validate(package));
            using var read = ExcelDocument.OpenReader(output.ToArray());
            Assert.True(read.Read()); Assert.Equal(When, read.GetDateTime(2)); Assert.True(read.IsDBNull(3));
            Assert.True(read.Read()); Assert.Equal(string.Empty, read.GetString(0)); Assert.True(read.IsDBNull(2));
            Assert.Equal(string.Empty, read.GetString(3)); Assert.False(read.Read());
        }

        [Fact]
        public void TableRowExportMaterializesSourceOnceAndRetainsRowSelections() {
            int enumerations = 0, callbacks = 0;
            IEnumerable<int> Rows() { Assert.Equal(1, ++enumerations); yield return 1; yield return 2; }
            var options = Options(); options.RequireStreaming = false; options.CreateTable = true;
            using var output = new MemoryStream();
            var destination6 = output;

            var writeOptions6 = options ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions6 = writeOptions6.Clone();
            writeOptions6.LeaveOpen = true;
            using (var workbookWriter6 = ExcelDocument.CreateWriter(destination6, writeOptions6)) {
                workbookWriter6.WriteTable(writeOptions6.SheetName, Rows(), new[] { "Name", "Amount" }, (row, value) => {
                    callbacks++;
                    row.RowStyle(value == 1 ? "Emphasis" : null).Write("A").Write(value);
                });
            }

            if (destination6.CanSeek)
                destination6.Position = 0;
            Assert.Equal(2, callbacks);
            using var package = SpreadsheetDocument.Open(output, false);
            WorksheetPart sheet = package.WorkbookPart!.WorksheetParts.Single();
            Assert.Equal("A1:B3", sheet.TableDefinitionParts.Single().Table.Reference!.Value);
            Row[] rows = sheet.Worksheet.Descendants<Row>().ToArray();
            Assert.NotNull(rows[1].StyleIndex); Assert.Null(rows[2].StyleIndex);
            Assert.NotNull(rows[2].Elements<Cell>().Last().StyleIndex);
        }

        [Fact]
        public async Task InvalidStylesRejectAsyncAndDataReaderBeforeReading() {
            using var output = new MemoryStream(); output.WriteByte(42);
            bool enumerated = false;
            async IAsyncEnumerable<int> Rows() { enumerated = true; await Task.CompletedTask; yield return 1; }
            var options = SingleColumnOptions(); options.DefaultRowStyle = "Missing";
            await Assert.ThrowsAsync<ArgumentException>(async () => {
                var destination7 = output;
                var writeOptions7 = options ?? new ExcelWriterOptions {
                    SharedStrings = false,
                    CreateTable = false
                };
                writeOptions7 = writeOptions7.Clone();
                writeOptions7.LeaveOpen = true;
                using (var workbookWriter7 = ExcelDocument.CreateWriter(destination7, writeOptions7)) {
                    await workbookWriter7.WriteTableAsync(writeOptions7.SheetName, Rows(), new[] { "A" }, (row, _) => row.Write(1));
                }
            });
            Assert.False(enumerated); Assert.True(output.CanWrite);
            var table = new DataTable(); table.Columns.Add("A", typeof(int)); table.Rows.Add(1);
            using var source = table.CreateDataReader();
            Assert.Throws<ArgumentException>(() => {
                var destination8 = output;
                var writeOptions8 = options ?? new ExcelWriterOptions {
                    SharedStrings = false,
                    CreateTable = false
                };
                writeOptions8 = writeOptions8.Clone();
                writeOptions8.LeaveOpen = true;
                using (var workbookWriter8 = ExcelDocument.CreateWriter(destination8, writeOptions8)) {
                    return workbookWriter8.WriteTable(writeOptions8.SheetName, source);
                }
            });
            Assert.True(output.CanWrite); Assert.True(source.Read()); Assert.Equal(1, source.GetInt32(0));
        }

        [Fact]
        public void StandaloneDefinitionsAreUsableNamedStylesAndReplacementPreservesOtherStyles() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(12.5); sheet.Cell(1, 2).Value("Other");
            var definition = new ExcelStyleDefinition { Bold = true, BackgroundColor = OfficeColor.Yellow, NumberFormat = "0.00" };
            document.DefineNamedStyle(" Highlight ", definition);
            definition.Bold = false;
            sheet.ApplyNamedStyle("highlight", "A1:A1");
            Assert.True(sheet.Cell(1, 1).GetStyle().Bold);
            Assert.Equal("0.00", sheet.Cell(1, 1).GetStyle().NumberFormatCode);
            Assert.False(sheet.Cell(1, 2).GetStyle().Bold);
            document.DefineNamedStyle("Highlight", new ExcelStyleDefinition { Italic = true });
            Assert.False(sheet.Cell(1, 1).GetStyle().Bold);
            Assert.True(sheet.Cell(1, 1).GetStyle().Italic);
            using var loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.True(loaded.Sheets[0].Cell(1, 1).GetStyle().Italic);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void InvalidDeclarationsRejectBeforeConsumingSource(int failure) {
            var options = Options();
            switch (failure) {
                case 0: options.DefaultRowStyle = "Missing"; break;
                case 1: options.ColumnStyles = new Dictionary<int, string> { [5] = "Amount" }; break;
                case 2: options.Styles = new Dictionary<string, ExcelStyleDefinition> { ["Normal"] = new() }; break;
                case 3: options.Styles = new Dictionary<string, ExcelStyleDefinition> { ["Emphasis"] = new() { FontSize = global::OfficeIMO.OfficeLength.Zero } }; break;
                case 4: options.Styles = new Dictionary<string, ExcelStyleDefinition> { ["Emphasis"] = new() { NumberFormat = "bad\0format" } }; break;
            }
            using var output = new MemoryStream(); output.Write(new byte[] { 1, 2, 3 }, 0, 3);
            bool enumerated = false;
            IEnumerable<int> Rows() { enumerated = true; yield return 1; }
            Assert.ThrowsAny<ArgumentException>(() => {
                var destination9 = output;
                var writeOptions9 = options ?? new ExcelWriterOptions {
                    SharedStrings = false,
                    CreateTable = false
                };
                writeOptions9 = writeOptions9.Clone();
                writeOptions9.LeaveOpen = true;
                using (var workbookWriter9 = ExcelDocument.CreateWriter(destination9, writeOptions9)) {
                    return workbookWriter9.WriteTable(writeOptions9.SheetName, Rows(), Headers, (row, _) => row.Write(1));
                }
            });
            Assert.False(enumerated); Assert.True(output.CanWrite);
        }

        [Fact]
        public void SelectionsRejectUnknownAndLateRowStylesWithoutChangingCurrentCell() {
            using var output = new MemoryStream();
            var destination10 = output;

            var writeOptions10 = Options() ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions10 = writeOptions10.Clone();
            writeOptions10.LeaveOpen = true;
            using (var workbookWriter10 = ExcelDocument.CreateWriter(destination10, writeOptions10)) {
                workbookWriter10.WriteTable(writeOptions10.SheetName, new[] { 1 }, new[] { "A", "B" }, (row, _) => {
                    Assert.Throws<KeyNotFoundException>(() => row.RowStyle("Missing"));
                    row.Write(1);
                    Assert.Throws<InvalidOperationException>(() => row.RowStyle("Plain"));
                    Assert.Throws<KeyNotFoundException>(() => row.NextCellStyle("Missing"));
                    row.Write(2);
                });
            }

            if (destination10.CanSeek)
                destination10.Position = 0;
            using var package = SpreadsheetDocument.Open(output, false);
            Row row = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Row>().Last();
            Assert.True(row.CustomFormat!.Value); Assert.All(row.Elements<Cell>(), cell => Assert.Equal(row.StyleIndex!.Value, cell.StyleIndex!.Value));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task CancellationDisposesSinglePassSourceAndLeavesDestinationOpen(bool asynchronous) {
            using var output = new MemoryStream();
            using var cancellation = new CancellationTokenSource();
            int enumerations = 0, callbacks = 0; bool disposed = false;
            IEnumerable<int> Rows() { try { Assert.Equal(1, ++enumerations); yield return 1; yield return 2; } finally { disposed = true; } }
            async IAsyncEnumerable<int> AsyncRows() { foreach (int value in Rows()) { await Task.CompletedTask; yield return value; } }
            void Write(ExcelDocument.ExcelTabularRowWriter row, int value) { callbacks++; row.Write(value); cancellation.Cancel(); }
            if (asynchronous) await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => {
                var destination11 = output;
                var writeOptions11 = SingleColumnOptions() ?? new ExcelWriterOptions {
                    SharedStrings = false,
                    CreateTable = false
                };
                writeOptions11 = writeOptions11.Clone();
                writeOptions11.LeaveOpen = true;
                using (var workbookWriter11 = ExcelDocument.CreateWriter(destination11, writeOptions11)) {
                    await workbookWriter11.WriteTableAsync(writeOptions11.SheetName, AsyncRows(), new[] { "Id" }, Write, cancellation.Token);
                }
            });
            else Assert.ThrowsAny<OperationCanceledException>(() => {
                var destination12 = output;
                var writeOptions12 = SingleColumnOptions() ?? new ExcelWriterOptions {
                    SharedStrings = false,
                    CreateTable = false
                };
                writeOptions12 = writeOptions12.Clone();
                writeOptions12.LeaveOpen = true;
                using (var workbookWriter12 = ExcelDocument.CreateWriter(destination12, writeOptions12)) {
                    return workbookWriter12.WriteTable(writeOptions12.SheetName, Rows(), new[] { "Id" }, Write, cancellation.Token);
                }
            });
            Assert.True(disposed); Assert.Equal(1, callbacks); Assert.True(output.CanWrite);
            output.SetLength(0);
            var destination13 = output;

            var writeOptions13 = SingleColumnOptions() ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions13 = writeOptions13.Clone();
            writeOptions13.LeaveOpen = true;
            using (var workbookWriter13 = ExcelDocument.CreateWriter(destination13, writeOptions13)) {
                workbookWriter13.WriteTable(writeOptions13.SheetName, new[] { 3 }, new[] { "Id" }, (row, value) => row.Write(value));
            }

            if (destination13.CanSeek)
                destination13.Position = 0;
            using var reader = ExcelDocument.OpenReader(output.ToArray()); Assert.True(reader.Read()); Assert.Equal(3, reader.GetInt32(0));
        }

        [Fact]
        public void PreCancellationLeavesDestinationOpenAndStyleDefinitionsAreFrozenBeforeEnumeration() {
            using var cancelled = new MemoryStream(); cancelled.WriteByte(42);
            using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() => {
                var destination14 = cancelled;
                var writeOptions14 = SingleColumnOptions() ?? new ExcelWriterOptions {
                    SharedStrings = false,
                    CreateTable = false
                };
                writeOptions14 = writeOptions14.Clone();
                writeOptions14.LeaveOpen = true;
                using (var workbookWriter14 = ExcelDocument.CreateWriter(destination14, writeOptions14)) {
                    return workbookWriter14.WriteTable(writeOptions14.SheetName, new[] { 1 }, new[] { "A" }, (row, _) => row.Write(1), cancellation.Token);
                }
            });
            Assert.True(cancelled.CanWrite);
            var options = SingleColumnOptions();
            IEnumerable<int> Rows() { options.Styles!["Emphasis"].Bold = false; yield return 1; }
            using var output = new MemoryStream();
            var destination15 = output;

            var writeOptions15 = options ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions15 = writeOptions15.Clone();
            writeOptions15.LeaveOpen = true;
            using (var workbookWriter15 = ExcelDocument.CreateWriter(destination15, writeOptions15)) {
                workbookWriter15.WriteTable(writeOptions15.SheetName, Rows(), new[] { "A" }, (row, _) => row.Write(1));
            }

            if (destination15.CanSeek)
                destination15.Position = 0;
            using var package = SpreadsheetDocument.Open(output, false);
            Row row = package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Row>().Last();
            Assert.NotNull(Font(package.WorkbookPart.WorkbookStylesPart!.Stylesheet, row.StyleIndex!.Value).Bold);
        }

#if NET8_0_OR_GREATER
        [Theory]
        [InlineData(false)]
        public void Utf8ValuesUseDeclaredInheritanceAndRemainSinglePass(bool shared) {
            using var output = new MemoryStream(); int enumerations = 0;
            IEnumerable<int> Rows() { Assert.Equal(1, ++enumerations); yield return 1; yield return 2; }
            var destination16 = output;

            var writeOptions16 = SingleColumnOptions(shared) ?? new ExcelWriterOptions {
                SharedStrings = false,
                CreateTable = false
            };

            writeOptions16 = writeOptions16.Clone();
            writeOptions16.LeaveOpen = true;
            using (var workbookWriter16 = ExcelDocument.CreateWriter(destination16, writeOptions16)) {
                workbookWriter16.WriteTable(writeOptions16.SheetName, Rows(), new[] { "Text" }, (row, _) => row.WriteUtf8("A & β"u8));
            }

            if (destination16.CanSeek)
                destination16.Position = 0;
            using var package = SpreadsheetDocument.Open(output, false);
            Assert.All(package.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Row>().Skip(1), row => {
                Assert.True(row.CustomFormat!.Value); Assert.Equal(row.StyleIndex!.Value, row.Elements<Cell>().Single().StyleIndex!.Value);
            });
            using var reader = ExcelDocument.OpenReader(output.ToArray());
            Assert.True(reader.Read()); Assert.Equal("A & β", reader.GetString(0)); Assert.True(reader.Read()); Assert.Equal("A & β", reader.GetString(0));
        }
#endif
        private static CellFormat Format(Stylesheet styles, uint index) => styles.CellFormats!.Elements<CellFormat>().ElementAt((int)index);
        private static Font Font(Stylesheet styles, uint index) => styles.Fonts!.Elements<Font>().ElementAt((int)Format(styles, index).FontId!.Value);
    }
}

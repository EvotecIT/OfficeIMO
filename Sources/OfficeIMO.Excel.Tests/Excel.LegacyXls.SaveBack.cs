using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls.Biff;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_ColumnRangeEndingOnePastTheLastColumnSavesBack() {
            byte[] stream = ReadWorkbookStream(CreateLegacyWorkbook(sheet => {
                sheet.Cell(1, 1).Value("Data");
                sheet.ColumnWidth(256, ExcelColumnWidth.Characters(20));
            }));
            BiffRecord column = BiffRecordReader.ReadRecords(stream, new()).Last(record => record.Type == (ushort)BiffRecordType.ColInfo);
            // Excel ends a range that runs to the last column at index 256, one past column IV.
            Buffer.BlockCopy(BitConverter.GetBytes((ushort)256), 0, stream, column.Offset + 4 + 2, 2);
            byte[] source = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(stream);

            foreach (bool rewrite in new[] { false, true }) {
                using ExcelDocument document = ExcelDocument.Load(new MemoryStream(source));
                Assert.Equal(256, Assert.Single(document.Sheets[0].GetColumnDefinitions()).EndIndex);
                document.Sheets[0].Cell(2, 1).Value("Edited");
                using ExcelDocument saved = ReloadAsLegacy(document, new ExcelSaveOptions { Format = ExcelFileFormat.Xls, SafePreflight = rewrite });
                Assert.Equal("Edited", saved.Sheets[0].Cell(2, 1).GetValue<string>());
                Assert.Equal(20D, Assert.Single(saved.Sheets[0].GetColumnDefinitions()).Width!.Value.CharacterCount!.Value, 1);
            }
        }

        [Fact]
        public void LegacyXls_OnlyContentOutsideTheGridStopsASave() {
            var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xls };
            using ExcelDocument harmless = ExcelDocument.Create();
            ExcelSheet sheet = harmless.AddSheet("Grid");
            sheet.Cell(1, 1).Value("Data");
            sheet.ColumnWidth(300, ExcelColumnWidth.Characters(20));
            sheet.RowHeight(70000, global::OfficeIMO.OfficeLength.Points(30));
            using (ExcelDocument saved = ReloadAsLegacy(harmless, options)) Assert.Equal("Data", saved.Sheets[0].Cell(1, 1).GetValue<string>());

            foreach ((int row, int column) in new[] { (1, 257), (65537, 1) }) {
                using ExcelDocument value = ExcelDocument.Create();
                value.AddSheet("Grid").Cell(row, column).Value(1);
                Assert.ThrowsAny<Exception>(() => value.ToBytes(options));
                using ExcelDocument formula = ExcelDocument.Create();
                formula.AddSheet("Grid").Cell(row, column).Formula("1+1");
                Assert.ThrowsAny<Exception>(() => formula.ToBytes(options));

                using ExcelDocument fill = ExcelDocument.Create();
                fill.AddSheet("Grid").Cell(row, column).FillColor(global::OfficeIMO.OfficeColor.Parse("#FF0000"));
                Assert.Throws<OfficeConversionException>(() => fill.ToBytes(options));
                OfficeConversionReport report = fill.Save(new MemoryStream(), new ExcelSaveOptions {
                    Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report
                });
                Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "xls-write-style");
            }
        }

        [Fact]
        public void LegacyXls_SeparateColumnFormatAtTheSheetEndIsReportedAsLost() {
            var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xls };
            foreach (bool separate in new[] { true, false }) {
                using ExcelDocument created = ExcelDocument.Create();
                created.AddSheet("Grid").Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#FF0000"));
                using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                    Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                    uint style = worksheet.Descendants<Cell>().Single().StyleIndex!.Value;
                    worksheet.GetFirstChild<Columns>()?.Remove();
                    worksheet.InsertBefore(separate
                        ? new Columns(new Column { Min = 256, Max = 256, Style = style }, new Column { Min = 16384, Max = 16384, Style = style })
                        : new Columns(new Column { Min = 256, Max = 256, Style = style }, new Column { Min = 257, Max = 16384, Style = style }),
                        worksheet.GetFirstChild<SheetData>());
                });
                if (separate) Assert.Throws<OfficeConversionException>(() => document.ToBytes(options));
                else Assert.NotEmpty(document.ToBytes(options));
            }
        }

        [Fact]
        public void LegacyXls_ThemeFontIsSavedWithTheTypefaceOfTheCurrentTheme() {
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("Data").Cell(1, 1).Value("Text");
            global::OfficeIMO.OfficeTheme theme = global::OfficeIMO.OfficeTheme.Modern;
            created.ApplyTheme(theme.WithFonts(theme.Fonts.With(body: new global::OfficeIMO.OfficeThemeFont("Georgia", new[] { "serif" }))));
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Font font = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<Font>().First();
                font.RemoveAllChildren<FontName>();
                font.RemoveAllChildren<FontScheme>();
                font.Append(new FontName { Val = "Calibri" }, new FontScheme { Val = FontSchemeValues.Minor });
            });

            byte[] stream = ReadWorkbookStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

            string[] names = BiffRecordReader.ReadRecords(stream, new()).Where(record => record.Type == 0x0031)
                .Select(record => record.Payload[15] == 0 ? System.Text.Encoding.ASCII.GetString(record.Payload, 16, record.Payload[14])
                    : System.Text.Encoding.Unicode.GetString(record.Payload, 16, record.Payload[14] * 2)).ToArray();
            Assert.Contains("Georgia", names);
        }

        [Fact]
        public void LegacyXls_SheetWithoutIndexRecordsAndWithAddInFunctionsCanBeEdited() {
            byte[] stream = LegacyXlsTestWorkbookBuilder.CreateFormulaAddInUserDefinedFunctionWorkbookStream();
            // Some producers fill the stream up with zeros after its last record.
            byte[] padded = stream.Concat(new byte[37]).ToArray();
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(padded)));
            document.Sheets[0].Cell(3, 2).Value("Edited");

            byte[] bytes = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            ushort[] types = BiffRecordReader.ReadRecords(ReadWorkbookStream(bytes), new()).Select(record => record.Type).ToArray();
            Assert.Contains((ushort)0x01ae, types);
            Assert.Contains((ushort)0x020b, types);
            Assert.Contains((ushort)0x0200, types);
            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(bytes));
            Assert.Equal("Edited", saved.Sheets[0].Cell(3, 2).GetValue<string>());
            Assert.Contains("MYUDF", ExcelWorksheetScan.Cells(saved.Sheets[0].GetOrCreateSheetData()).Single(cell => cell.Reference == "A1").CellFormula!.Text);
        }

        [Fact]
        public void LegacyXls_EditIsWrittenToTheStreamThatIsRead() {
            byte[] stream = ReadWorkbookStream(CreateLegacyWorkbook(sheet => sheet.Cell(1, 1).Value("Original")));
            byte[] source = OfficeCompoundFileWriter.Write(new[] {
                new OfficeCompoundStream("Book", new byte[] { 0x09, 0x08, 0x04, 0x00, 0x00, 0x05, 0x05, 0x00, 0x0a, 0x00, 0x00, 0x00 }),
                new OfficeCompoundStream("Workbook", stream)
            });
            foreach (bool rewrite in new[] { false, true }) {
                using ExcelDocument document = ExcelDocument.Load(new MemoryStream(source));
                document.Sheets[0].Cell(1, 1).Value("Edited");
                using ExcelDocument saved = ReloadAsLegacy(document, new ExcelSaveOptions { Format = ExcelFileFormat.Xls, SafePreflight = rewrite });
                Assert.Equal("Edited", saved.Sheets[0].Cell(1, 1).GetValue<string>());
            }
        }

        [Fact]
        public void LegacyXls_EditedTextOfALinkedCellIsKept() {
            byte[] source = CreateLegacyWorkbook(sheet => sheet.SetHyperlink(1, 1, "https://example.com/", display: "Original"));
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(source));
            document.Sheets[0].Cell(1, 1).Value("Edited");
            using ExcelDocument saved = ReloadAsLegacy(document, new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            Assert.Equal("Edited", saved.Sheets[0].Cell(1, 1).GetValue<string>());
            Assert.Single(saved.Sheets[0].GetHyperlinks());
        }

        [Fact]
        public void LegacyXls_PatternFillWithAnAutomaticColorKeepsThatColor() {
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("Data").Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#C0C0C0"));
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                PatternFill fill = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fills!.Elements<Fill>()
                    .Select(item => item.PatternFill!).Single(item => item.PatternType?.Value == PatternValues.Solid);
                fill.PatternType = PatternValues.LightUp;
                fill.ForegroundColor = null;
                fill.BackgroundColor = new BackgroundColor { Rgb = "FFC0C0C0" };
            });

            byte[] stream = ReadWorkbookStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

            ushort[] patterned = BiffRecordReader.ReadRecords(stream, new())
                .Where(record => record.Type == 0x00e0 && record.Payload[17] >> 2 == 14)
                .Select(record => BiffRecordReader.ReadUInt16(record.Payload, 18)).ToArray();
            // 0x40 is the automatic pattern color.
            Assert.NotEmpty(patterned);
            Assert.All(patterned, colors => Assert.Equal(0x40, colors & 0x7f));
            Assert.All(patterned, colors => Assert.NotEqual(0x41, (colors >> 7) & 0x7f));
        }

        private static byte[] CreateLegacyWorkbook(Action<ExcelSheet> fill) {
            using ExcelDocument document = ExcelDocument.Create();
            fill(document.AddSheet("Data"));
            return document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        }

        private static byte[] ReadWorkbookStream(byte[] file) {
            Assert.True(OfficeCompoundFileReader.TryRead(file, out OfficeCompoundFile? compound, out string? error), error);
            return compound!.Streams["Workbook"].ToArray();
        }

        private static ExcelDocument ReloadAsLegacy(ExcelDocument document, ExcelSaveOptions options) =>
            ExcelDocument.Load(new MemoryStream(document.ToBytes(options)));
    }
}

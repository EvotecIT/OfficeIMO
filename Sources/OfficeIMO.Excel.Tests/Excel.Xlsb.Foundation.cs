using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Write;
using DocumentFormat.OpenXml.Spreadsheet;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Xlsb_DefaultRecordBudgetCanRepresentTheDefaultCellBudget() {
            var options = new XlsbImportOptions();

            Assert.True(options.MaxRecordCount > options.MaxCells);
            // Several full sheets fit, as far as their cells do.
            Assert.True(options.MaxRowDefinitions >= Math.Max(options.MaxCells, 2 * 1_048_576));
        }

        [Fact]
        public void Xlsb_RecordReader_FramesCanonicalWorkbookBoundaryRecords() {
            byte[] bytes = {
                0x83, 0x01, 0x00, // BrtBeginBook (131), empty payload
                0x84, 0x01, 0x00  // BrtEndBook (132), empty payload
            };

            using var stream = new MemoryStream(bytes, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(stream);

            Assert.Collection(records,
                begin => {
                    Assert.Equal(0, begin.Offset);
                    Assert.Equal(3, begin.HeaderSize);
                    Assert.Equal(131, begin.Type);
                    Assert.Empty(begin.Data);
                },
                end => {
                    Assert.Equal(3, end.Offset);
                    Assert.Equal(3, end.HeaderSize);
                    Assert.Equal(132, end.Type);
                    Assert.Empty(end.Data);
                });
        }

        [Fact]
        public void Xlsb_RecordReader_DecodesMultiByteTypeAndSize() {
            byte[] bytes = new byte[204];
            bytes[0] = 0xFD;
            bytes[1] = 0x04; // BrtCommentText (637)
            bytes[2] = 0xC8;
            bytes[3] = 0x01; // 200 payload bytes
            for (int index = 4; index < bytes.Length; index++) {
                bytes[index] = (byte)(index - 4);
            }

            using var stream = new MemoryStream(bytes, writable: false);
            XlsbRecord record = Assert.Single(XlsbRecordReader.ReadAll(stream));

            Assert.Equal(637, record.Type);
            Assert.Equal(200, record.Size);
            Assert.Equal(4, record.HeaderSize);
            Assert.Equal(0, record.Data[0]);
            Assert.Equal(199, record.Data[199]);
        }

        [Fact]
        public void Xlsb_RecordWriter_ProducesCanonicalReaderCompatibleFraming() {
            byte[] payload = Enumerable.Range(0, 200).Select(index => (byte)index).ToArray();
            using var stream = new MemoryStream();

            XlsbRecordWriter.Write(stream, 637, payload);

            Assert.Equal(204, stream.Length);
            stream.Position = 0;
            XlsbRecord record = Assert.Single(XlsbRecordReader.ReadAll(stream));
            Assert.Equal(637, record.Type);
            Assert.Equal(payload, record.Data);
        }

        [Fact]
        public void Xlsb_FormulaReader_DecodesUnicodeStringsErrorsAndAttributeControlledIf() {
            byte[] ifTokens = {
                0x1D, 0x01,
                0x19, 0x02, 0x00, 0x00,
                0x17, 0x03, 0x00, (byte)'Y', 0x00, (byte)'e', 0x00, (byte)'s', 0x00,
                0x19, 0x08, 0x00, 0x00,
                0x17, 0x02, 0x00, (byte)'N', 0x00, (byte)'o', 0x00,
                0x19, 0x08, 0x00, 0x00,
                0x22, 0x03, 0x01, 0x00
            };
            byte[] concatenationTokens = {
                0x17, 0x03, 0x00, (byte)'A', 0x00, (byte)'"', 0x00, (byte)'B', 0x00,
                0x17, 0x01, 0x00, (byte)'!', 0x00,
                0x08
            };

            Assert.True(XlsbFormulaTextReader.TryRead(ifTokens, out string? conditional));
            Assert.True(XlsbFormulaTextReader.TryRead(concatenationTokens, out string? concatenation));
            Assert.True(XlsbFormulaTextReader.TryRead(new byte[] { 0x1C, 0x2A }, out string? error));
            Assert.True(XlsbFormulaTextReader.TryRead(new byte[] { 0x1E, 0x01, 0x00, 0x19, 0x10, 0x00, 0x00 }, out string? sum));
            Assert.Equal("IF(TRUE,\"Yes\",\"No\")", conditional);
            Assert.Equal("\"A\"\"B\"&\"!\"", concatenation);
            Assert.Equal("#N/A", error);
            Assert.Equal("SUM(1)", sum);
        }

        [Theory]
        [InlineData(new byte[] { 0x83 })]
        [InlineData(new byte[] { 0x83, 0x01, 0x80 })]
        [InlineData(new byte[] { 0x01, 0x02, 0xAA })]
        public void Xlsb_RecordReader_RejectsTruncatedRecords(byte[] bytes) {
            using var stream = new MemoryStream(bytes, writable: false);

            Assert.Throws<EndOfStreamException>(() => XlsbRecordReader.ReadAll(stream));
        }

        [Fact]
        public void Xlsb_RecordReader_EnforcesAllocationLimitBeforeReadingPayload() {
            using var stream = new MemoryStream(new byte[] { 0x01, 0x02, 0xAA, 0xBB }, writable: false);

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                XlsbRecordReader.ReadAll(stream, maxRecordBytes: 1));

            Assert.Contains("configured limit of 1 byte", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_RecordReader_EnforcesWorkbookWideRecordBudget() {
            byte[] bytes = {
                0x83, 0x01, 0x00,
                0x84, 0x01, 0x00
            };
            using var stream = new MemoryStream(bytes, writable: false);

            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                XlsbRecordReader.ReadAll(stream, budget: new XlsbRecordReadBudget(1)));

            Assert.Contains("BIFF12 records", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_FormulaEncoder_RejectsDeepControlFunctionNesting() {
            string formula = "1";
            for (int index = 0; index < 66; index++) {
                formula = $"IF(TRUE,{formula},0)";
            }

            Assert.False(XlsbFormulaEncoder.TryEncode(
                formula, out _, out string? reason));
            Assert.Contains("nesting", reason, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_FormulaEncoder_HandlesNestedReferenceUnions() {
            string formula = "(A1)";
            for (int index = 0; index < 32; index++) formula = "(" + formula + ",B1)";

            Assert.True(XlsbFormulaEncoder.TryEncode(formula, out byte[] payload, out string? reason), reason);
            Assert.NotEmpty(payload);
        }

        [Fact]
        public void Xlsb_FormulaEncoder_RejectsDeepLegacyParserNesting() {
            string formula = new string('(', 65) + "1" + new string(')', 65);

            Assert.False(XlsbFormulaEncoder.TryEncode(
                formula, out _, out string? reason));
            Assert.Contains("nesting", reason, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_FormulaEncoder_RejectsExcessiveLegacyOperatorChains() {
            string postfix = "1" + new string('%', 300);
            string binary = string.Join("+", Enumerable.Repeat("1", 300));

            Assert.False(XlsbFormulaEncoder.TryEncode(postfix, out _, out string? postfixReason));
            Assert.False(XlsbFormulaEncoder.TryEncode(binary, out _, out string? binaryReason));
            Assert.Contains("nesting", postfixReason, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("nesting", binaryReason, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_WorkbookReader_EnforcesRowMetadataBudget() {
            byte[] package;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Rows");
                sheet.Cell(1, 1).Value("one");
                sheet.Cell(2, 1).Value("two");
                package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            }

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                XlsbWorkbookReader.Load(package,
                    new XlsbImportOptions { MaxRowDefinitions = 1 }));
            Assert.Equal("MaxRowDefinitions", exception.LimitName);

            Assert.Contains("row definitions", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_PackageDetector_UsesPackageContentInsteadOfExtension() {
            byte[] package = CreateMinimalXlsbPackage();

            Assert.True(XlsbPackageDetector.TryFindWorkbookPart(package, out string? workbookPart));
            Assert.Equal("xl/workbook.bin", workbookPart);
            Assert.Equal(ExcelFileFormat.Xlsb, ExcelDocumentLoadRouting.DetectFormat(package, "misleading.xlsx"));
        }

        // On Linux and macOS a package-root target such as "/xl/workbook.bin" also parses as an absolute file URI.
        [Fact]
        public void Xlsb_PackageDetector_AcceptsPackageRootWorkbookTarget() {
            byte[] package = CreateMinimalXlsbPackage();
            string relationships = PackageEntries.ReadText(package, "_rels/.rels");
            string rooted = relationships.Replace("Target=\"xl/workbook.bin\"", "Target=\"/xl/workbook.bin\"");
            Assert.NotEqual(relationships, rooted);
            package = PackageEntries.Replace(package, "_rels/.rels", rooted);

            Assert.True(XlsbPackageDetector.TryFindWorkbookPart(package, out string? workbookPart));
            Assert.Equal("xl/workbook.bin", workbookPart);
        }

        // .NET Framework's ZipArchive throws ArgumentException for an entry name that is not a valid path.
        [Fact]
        public void Xlsb_PackageDetector_TreatsEntryNamesThatAreNotPathsAsNoWorkbook() {
            using var output = new MemoryStream();
            using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                archive.CreateEntry("xl/workbook.bin");
                archive.CreateEntry("invalid_name.xml");
            }
            byte[] package = ReplaceAscii(output.ToArray(), "invalid_name", "invalid\0name");

            Assert.False(XlsbPackageDetector.TryFindWorkbookPart(package, out string? workbookPart));
            Assert.Null(workbookPart);
        }

        private static byte[] ReplaceAscii(byte[] data, string from, string to) {
            byte[] source = System.Text.Encoding.ASCII.GetBytes(from);
            byte[] target = System.Text.Encoding.ASCII.GetBytes(to);
            Assert.Equal(source.Length, target.Length);
            byte[] result = (byte[])data.Clone();
            int replaced = 0;
            for (int index = 0; index + source.Length <= result.Length; index++) {
                if (!result.AsSpan(index, source.Length).SequenceEqual(source)) continue;
                target.CopyTo(result, index);
                replaced++;
            }
            Assert.True(replaced >= 2, "Expected the name in the local and central directory headers.");
            return result;
        }

        [Fact]
        public void Xlsb_PackageDetector_DoesNotMisclassifyXmlWorkbookPackages() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("XML package");
            byte[] package = document.ToBytes();

            Assert.False(XlsbPackageDetector.TryFindWorkbookPart(package, out _));
            Assert.Equal(ExcelFileFormat.Xlsx, ExcelDocumentLoadRouting.DetectFormat(package, "misleading.xlsb"));
        }

        [Fact]
        public void Xlsb_PackageReader_RejectsOversizedUnreferencedPartsBeforeProjection() {
            byte[] package = PackageEntries.Add(CreateMinimalXlsbPackage(), "xl/media/unreferenced.bin", new byte[2_048]);
            var options = new XlsbImportOptions {
                MaxPartBytes = 1_024,
                MaxPackageBytes = 64 * 1_024
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                XlsbWorkbookReader.Load(package, options));
            Assert.Equal("MaxPartBytes", exception.LimitName);

            Assert.Contains("unreferenced.bin", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("configured limit", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_ExcelGeneratedFixture_HasCanonicalPackageAndWorkbookRecords() {
            string path = Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "basic-values-formula.xlsb");
            byte[] package = File.ReadAllBytes(path);

            Assert.True(XlsbPackageDetector.TryFindWorkbookPart(package, out string? workbookPart));
            Assert.Equal("xl/workbook.bin", workbookPart);
            Assert.Equal(ExcelFileFormat.Xlsb, ExcelDocumentLoadRouting.DetectFormat(package, path));

            using var packageStream = new MemoryStream(package, writable: false);
            using var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, leaveOpen: false);
            ZipArchiveEntry workbookEntry = Assert.Single(
                archive.Entries,
                entry => string.Equals(entry.FullName, workbookPart, StringComparison.OrdinalIgnoreCase));
            using Stream workbookStream = workbookEntry.Open();
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(workbookStream);

            Assert.NotEmpty(records);
            Assert.Equal(131, records[0].Type); // BrtBeginBook
            Assert.Equal(132, records[records.Count - 1].Type); // BrtEndBook
        }

        [Fact]
        public void Xlsb_ExcelGeneratedFixture_LoadsThroughNormalExcelDocumentSurface() {
            string path = Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "basic-values-formula.xlsb");

            using ExcelDocument document = ExcelDocument.Load(path);

            Assert.Equal(ExcelFileFormat.Xlsb, document.SourceFormat);
            Assert.Equal(path, document.SourcePath);
            ExcelSheet sheet = Assert.Single(document.Sheets);
            Assert.Equal("Arkusz1", sheet.Name);
            Assert.True(sheet.TryGetCellText(1, 1, out string? a1));
            Assert.True(sheet.TryGetCellText(1, 2, out string? b1));
            Assert.True(sheet.TryGetCellText(2, 1, out string? a2));
            Assert.True(sheet.TryGetCellText(2, 2, out string? b2));
            Assert.True(sheet.TryGetCellText(3, 2, out string? b3));
            Assert.Equal("Name", a1);
            Assert.Equal("Amount", b1);
            Assert.Equal("Alpha", a2);
            Assert.Equal("42", b2);
            Assert.Equal("50", b3);

            ExcelGridCell formulaCell = Assert.Single(ExcelWorksheetScan.FormulaCells(sheet.GetOrCreateSheetData()),
                cell => cell.Reference == "B3");
            Assert.Equal("SUM(B2,8)", formulaCell.CellFormula?.Text);
            CalculationProperties calculation = Assert.IsType<CalculationProperties>(
                document.SdkWorkbookPart().Workbook.GetFirstChild<CalculationProperties>());
            Assert.Equal(181029U, calculation.CalculationId?.Value);
            Assert.Equal(CalculateModeValues.Auto, calculation.CalculationMode?.Value);
            Assert.Equal(100U, calculation.IterateCount?.Value);
            Assert.Equal(0.001D, calculation.IterateDelta?.Value);
            Assert.Equal(ReferenceModeValues.A1, calculation.ReferenceMode?.Value);
            Assert.True(calculation.FullPrecision?.Value);
            Assert.True(calculation.CalculationCompleted?.Value);
            Assert.True(calculation.CalculationOnSave?.Value);
            Assert.True(calculation.ConcurrentCalculation?.Value);
            Assert.Null(calculation.ConcurrentManualCount);
            Assert.NotEmpty(document.XlsbPreservedRecords);
            Assert.Contains(document.XlsbImportDiagnostics, diagnostic => diagnostic.Code == "xlsb-records-preserved");
        }

        [Fact]
        public void Xlsb_NormalLoad_ReadOnlyModeUsesReadOnlyPackageAndRejectsSave() {
            using ExcelDocument document = ExcelDocument.Load(
                GetExcelGeneratedXlsbFixturePath(),
                new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });

            Assert.Equal(OfficeIMO.OfficeDocumentAccessMode.ReadOnly, document.AccessMode);
            Assert.Equal(FileAccess.Read, document.FileOpenAccess);
            Assert.Equal(ExcelFileFormat.Xlsb, document.SourceFormat);
            Assert.True(document.Sheets[0].TryGetCellText(2, 2, out string? value));
            Assert.Equal("42", value);

            using var destination = new MemoryStream();
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                document.Save(destination, ExcelFileFormat.Xlsb));
            Assert.Contains("read-only", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(0, destination.Length);
        }

        [Fact]
        public void Xlsb_StyledExcelFixture_ProjectsDateSystemFormatsAndCellStyles() {
            using ExcelDocument document = ExcelDocument.Load(GetStyledExcelGeneratedXlsbFixturePath());

            Assert.Equal(ExcelFileFormat.Xlsb, document.SourceFormat);
            Assert.Equal(ExcelDateSystem.NineteenFour, document.DateSystem);
            ExcelSheet sheet = Assert.Single(document.Sheets);
            Assert.Equal("StylesDates", sheet.Name);

            Stylesheet stylesheet = document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            Assert.Equal(3U, stylesheet.Fonts!.Count!.Value);
            Assert.Equal(4U, stylesheet.Fills!.Count!.Value);
            Assert.Equal(3U, stylesheet.Borders!.Count!.Value);
            Assert.Equal(1U, stylesheet.CellStyleFormats!.Count!.Value);
            Assert.Equal(6U, stylesheet.CellFormats!.Count!.Value);
            Assert.Contains(stylesheet.NumberingFormats!.Elements<NumberingFormat>(), format =>
                format.NumberFormatId?.Value == 164U && format.FormatCode?.Value == "yyyy\\-mm\\-dd");
            Assert.Contains(stylesheet.NumberingFormats!.Elements<NumberingFormat>(), format =>
                format.NumberFormatId?.Value == 165U && format.FormatCode?.Value == "0.0000");

            ExcelNativeCellValueInfo date = AssertCellValue(sheet, 2, 1);
            Assert.Equal(ExcelCellValueKind.DateTime, date.Kind);
            Assert.Equal(new DateTime(2024, 2, 29), date.DateTimeValue);
            Assert.Equal(2U, sheet.Cell(2, 1).GetStyle().StyleIndex);
            Assert.Equal("yyyy\\-mm\\-dd", sheet.Cell(2, 1).GetStyle().NumberFormatCode);

            ExcelCellStyleInfo heading = sheet.Cell(1, 1).GetStyle();
            Assert.Equal(1U, heading.StyleIndex);
            Assert.True(heading.Bold);
            Assert.Equal("solid", heading.FillPatternToken);
            Assert.NotNull(heading.Border);

            ExcelCellStyleInfo percent = sheet.Cell(3, 1).GetStyle();
            Assert.Equal(3U, percent.StyleIndex);
            Assert.Equal(10U, percent.NumberFormatId);

            ExcelCellStyleInfo precise = sheet.Cell(4, 1).GetStyle();
            Assert.Equal(4U, precise.StyleIndex);
            Assert.Equal("0.0000", precise.NumberFormatCode);

            ExcelCellStyleInfo decorated = sheet.Cell(5, 1).GetStyle();
            Assert.Equal(5U, decorated.StyleIndex);
            Assert.Equal("solid", decorated.FillPatternToken);
            Assert.Equal("center", decorated.HorizontalAlignmentToken);
            Assert.Equal(15, decorated.TextRotation);
            Assert.True(decorated.WrapText);
            Assert.NotNull(decorated.Border);

            ExcelGridCell formulaCell = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                cell => string.Equals(cell.Reference, "B2", StringComparison.Ordinal));
            Assert.Equal("SUM(A3,A4)", formulaCell.CellFormula?.Text);
            Assert.True(sheet.TryGetCellText(2, 2, out string? cachedFormulaValue));
            Assert.Equal("1234.6928", cachedFormulaValue);
            Assert.Equal(4U, formulaCell.StyleIndex);

            ExcelNativeCellValueInfo boolean = AssertCellValue(sheet, 3, 2);
            Assert.Equal(ExcelCellValueKind.Boolean, boolean.Kind);
            Assert.Equal("1", boolean.RawValue);
        }

        [Fact]
        public void Xlsb_StyledExcelFixture_NativeRewritePreservesStylesDatesAndFormulaPayload() {
            byte[] original = File.ReadAllBytes(GetStyledExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].Cell(3, 1).Value(0.2D);

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            ExcelSheet sheet = Assert.Single(reloaded.Sheets);
            Assert.Equal(ExcelDateSystem.NineteenFour, reloaded.DateSystem);
            Assert.Equal(3U, sheet.Cell(3, 1).GetStyle().StyleIndex);
            Assert.Equal(10U, sheet.Cell(3, 1).GetStyle().NumberFormatId);
            Assert.Equal(new DateTime(2024, 2, 29), AssertCellValue(sheet, 2, 1).DateTimeValue);
            Assert.True(sheet.TryGetCellText(3, 1, out string? percentValue));
            Assert.Equal("0.2", percentValue);
            ExcelGridCell formulaCell = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                cell => string.Equals(cell.Reference, "B2", StringComparison.Ordinal));
            Assert.Equal("SUM(A3,A4)", formulaCell.CellFormula?.Text);
            AssertFormulaPayloadEqual(original, rewritten, "xl/worksheets/sheet1.bin", (2, 2));
            AssertPackageEntriesEqualExcept(original, rewritten, PartsOfAnEditedCellTable);
        }

        [Fact]
        public void Xlsb_StyledExcelFixture_ConvertsToEditableXlsxWithFormattingIntact() {
            using ExcelDocument source = ExcelDocument.Load(GetStyledExcelGeneratedXlsbFixturePath());
            using var destination = new MemoryStream();

            source.Save(destination, ExcelFileFormat.Xlsx);

            using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(destination.ToArray(), writable: false));
            ExcelSheet sheet = Assert.Single(converted.Sheets);
            Assert.Equal(ExcelDateSystem.NineteenFour, converted.DateSystem);
            Assert.Equal(new DateTime(2024, 2, 29), AssertCellValue(sheet, 2, 1).DateTimeValue);
            Assert.True(sheet.Cell(1, 1).GetStyle().Bold);
            Assert.Equal("solid", sheet.Cell(5, 1).GetStyle().FillPatternToken);
            Assert.Equal(15, sheet.Cell(5, 1).GetStyle().TextRotation);
            Assert.Equal("SUM(A3,A4)", sheet.Cell(2, 2).GetValue().Formula);
        }

        [Fact]
        public void Xlsb_GeometryFixture_ProjectsDimensionsRowsColumnsPanesAndMerges() {
            using ExcelDocument document = ExcelDocument.Load(GetGeometryExcelGeneratedXlsbFixturePath());

            ExcelSheet sheet = Assert.Single(document.Sheets);
            Assert.Equal("Geometry", sheet.Name);
            Worksheet worksheet = sheet.SdkWorksheetPart().Worksheet;
            Assert.Equal("A1:D5", worksheet.GetFirstChild<SheetDimension>()?.Reference?.Value);

            SheetFormatProperties format = Assert.IsType<SheetFormatProperties>(worksheet.GetFirstChild<SheetFormatProperties>());
            Assert.Equal(9D, format.DefaultColumnWidth?.Value);
            Assert.Equal(18D, format.DefaultRowHeight?.Value);
            Assert.True(format.CustomHeight?.Value);
            Assert.Equal((byte)2, format.OutlineLevelRow?.Value);
            Assert.Equal((byte)1, format.OutlineLevelColumn?.Value);

            Column[] columns = Assert.IsType<Columns>(worksheet.GetFirstChild<Columns>()).Elements<Column>().ToArray();
            Assert.Equal(4, columns.Length);
            AssertColumn(columns[0], 1, 1, 18D, hidden: false, outlineLevel: 0, collapsed: false);
            AssertColumn(columns[1], 2, 2, 12D, hidden: false, outlineLevel: 1, collapsed: false);
            AssertColumn(columns[2], 3, 3, 12D, hidden: false, outlineLevel: 1, collapsed: true);
            AssertColumn(columns[3], 4, 4, 8D, hidden: true, outlineLevel: 0, collapsed: false);

            IReadOnlyDictionary<int, ExcelRowInfo> rows = sheet.GetRowDefinitions().ToDictionary(row => row.Index);
            // Rows 2 to 5 have an automatic height of 15 points, which differs from the 18-point sheet default.
            Assert.Equal(5, rows.Count);
            Assert.All(rows.Values.Where(row => row.Index > 1), row => {
                Assert.Equal(15D, row.Height?.ToPoints());
                Assert.False(row.CustomHeight);
            });
            Assert.Equal(30D, (rows[1].Height?.ToPoints()));
            Assert.True(rows[1].CustomHeight);
            Assert.True(rows[3].Hidden);
            Assert.Equal((byte)2, rows[4].OutlineLevel);
            Assert.True(rows[4].Collapsed);

            ExcelMergedRangeInfo merge = Assert.Single(sheet.GetMergedRanges());
            Assert.Equal("A1:C1", merge.A1Range);

            Pane pane = Assert.IsType<Pane>(worksheet.GetFirstChild<SheetViews>()?.GetFirstChild<SheetView>()?.GetFirstChild<Pane>());
            Assert.Equal(1D, pane.HorizontalSplit?.Value);
            Assert.Equal(1D, pane.VerticalSplit?.Value);
            Assert.Equal("B2", pane.TopLeftCell?.Value);
            Assert.Equal(PaneValues.BottomRight, pane.ActivePane?.Value);
            Assert.Equal(PaneStateValues.FrozenSplit, pane.State?.Value);
        }

        [Fact]
        public void Xlsb_GeometryFixture_NativeRewritePreservesWorksheetMetadata() {
            byte[] original = File.ReadAllBytes(GetGeometryExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].Cell(2, 1).Value("Edited");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            ExcelSheet sheet = Assert.Single(reloaded.Sheets);
            Assert.True(sheet.TryGetCellText(2, 1, out string? value));
            Assert.Equal("Edited", value);
            Assert.Equal("A1:D5", sheet.SdkWorksheetPart().Worksheet.GetFirstChild<SheetDimension>()?.Reference?.Value);
            Assert.Equal("A1:C1", Assert.Single(sheet.GetMergedRanges()).A1Range);
            Assert.Equal(30D, (sheet.GetRowDefinitions().Single(row => row.Index == 1).Height?.ToPoints()));
            Assert.True(sheet.GetColumnDefinitions().Single(column => column.StartIndex == 4).Hidden);
            Assert.Equal(PaneStateValues.FrozenSplit, sheet.SdkWorksheetPart().Worksheet
                .GetFirstChild<SheetViews>()?.GetFirstChild<SheetView>()?.GetFirstChild<Pane>()?.State?.Value);
            AssertPackageEntriesEqualExcept(original, rewritten, "xl/worksheets/sheet1.bin");
            AssertWorksheetRecordsEqualExceptCells(original, rewritten, "xl/worksheets/sheet1.bin", (2, 1));
        }

        [Fact]
        public void Xlsb_GeometryFixture_ConvertsToXlsxWithWorksheetMetadataIntact() {
            using ExcelDocument source = ExcelDocument.Load(GetGeometryExcelGeneratedXlsbFixturePath());
            using var destination = new MemoryStream();

            source.Save(destination, ExcelFileFormat.Xlsx);

            using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(destination.ToArray(), writable: false));
            ExcelSheet sheet = Assert.Single(converted.Sheets);
            Assert.Equal("A1:D5", sheet.SdkWorksheetPart().Worksheet.GetFirstChild<SheetDimension>()?.Reference?.Value);
            Assert.Equal(ExcelColumnWidth.Characters(9D), sheet.DefaultColumnWidth);
            Assert.Equal(OfficeIMO.OfficeLength.Points(18D), sheet.DefaultRowHeight);
            Assert.Equal("A1:C1", Assert.Single(sheet.GetMergedRanges()).A1Range);
            Assert.Equal(30D, (sheet.GetRowDefinitions().Single(row => row.Index == 1).Height?.ToPoints()));
            Assert.True(sheet.GetRowDefinitions().Single(row => row.Index == 3).Hidden);
            Assert.True(sheet.GetColumnDefinitions().Single(column => column.StartIndex == 4).Hidden);
            Pane pane = Assert.IsType<Pane>(sheet.SdkWorksheetPart().Worksheet
                .GetFirstChild<SheetViews>()?.GetFirstChild<SheetView>()?.GetFirstChild<Pane>());
            Assert.Equal("B2", pane.TopLeftCell?.Value);
        }

        [Fact]
        public void Xlsb_HyperlinkFixture_ProjectsExternalAndInternalLinks() {
            using ExcelDocument document = ExcelDocument.Load(GetHyperlinkExcelGeneratedXlsbFixturePath());

            Assert.Equal(2, document.Sheets.Count);
            ExcelSheet links = document.Sheets[0];
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = links.GetHyperlinks();
            Assert.Equal(2, hyperlinks.Count);
            Assert.True(hyperlinks["A1"].IsExternal);
            Assert.Equal("https://example.org/officeimo?source=xlsb", hyperlinks["A1"].Target);
            Assert.Equal("External screen tip", hyperlinks["A1"].Tooltip);
            Assert.False(hyperlinks["A2"].IsExternal);
            Assert.Equal("'Target Sheet'!B2", hyperlinks["A2"].Target);
            Assert.Equal("Internal screen tip", hyperlinks["A2"].Tooltip);
            Assert.True(links.TryGetCellText(1, 1, out string? externalDisplay));
            Assert.True(links.TryGetCellText(2, 1, out string? internalDisplay));
            Assert.Equal("External link", externalDisplay);
            Assert.Equal("Internal link", internalDisplay);
        }

        [Fact]
        public void Xlsb_HyperlinkFixture_NativeRewritePreservesLinkRecordsAndRelationships() {
            byte[] original = File.ReadAllBytes(GetHyperlinkExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].Cell(3, 1).Value("Edited plain value");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = reloaded.Sheets[0].GetHyperlinks();
            Assert.Equal("https://example.org/officeimo?source=xlsb", hyperlinks["A1"].Target);
            Assert.Equal("'Target Sheet'!B2", hyperlinks["A2"].Target);
            Assert.True(reloaded.Sheets[0].TryGetCellText(3, 1, out string? value));
            Assert.Equal("Edited plain value", value);
            AssertPackageEntriesEqualExcept(original, rewritten, "xl/worksheets/sheet1.bin");
            AssertWorksheetRecordsEqualExceptCells(original, rewritten, "xl/worksheets/sheet1.bin", (3, 1));
        }

        [Fact]
        public void Xlsb_HyperlinkFixture_ConvertsToXlsxWithLinksIntact() {
            using ExcelDocument source = ExcelDocument.Load(GetHyperlinkExcelGeneratedXlsbFixturePath());
            using var destination = new MemoryStream();

            source.Save(destination, ExcelFileFormat.Xlsx);

            using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(destination.ToArray(), writable: false));
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = converted.Sheets[0].GetHyperlinks();
            Assert.Equal(2, hyperlinks.Count);
            Assert.Equal("https://example.org/officeimo?source=xlsb", hyperlinks["A1"].Target);
            Assert.Equal("External screen tip", hyperlinks["A1"].Tooltip);
            Assert.Equal("'Target Sheet'!B2", hyperlinks["A2"].Target);
            Assert.Equal("Internal screen tip", hyperlinks["A2"].Tooltip);
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_RewritesInternalTargetAndPreservesOtherParts() {
            byte[] original = File.ReadAllBytes(GetHyperlinkExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].SetInternalLink(
                2,
                1,
                "'Target Sheet'!C3",
                display: "Internal link",
                style: false,
                tooltip: "Updated internal screen tip");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = reloaded.Sheets[0].GetHyperlinks();
            Assert.Equal("https://example.org/officeimo?source=xlsb", hyperlinks["A1"].Target);
            Assert.Equal("'Target Sheet'!C3", hyperlinks["A2"].Target);
            Assert.Equal("Updated internal screen tip", hyperlinks["A2"].Tooltip);
            AssertPackageEntriesEqualExcept(original, rewritten, "xl/worksheets/sheet1.bin");
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_RewritesExternalRelationship() {
            byte[] original = File.ReadAllBytes(GetHyperlinkExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].SetHyperlink(
                1,
                1,
                "https://example.org/updated?source=xlsb&mode=rewrite",
                display: document.Sheets[0].Cell(1, 1).GetValue<string>(),
                style: false,
                tooltip: "Updated external screen tip");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = reloaded.Sheets[0].GetHyperlinks();
            Assert.Equal("https://example.org/updated?source=xlsb&mode=rewrite", hyperlinks["A1"].Target);
            Assert.Equal("Updated external screen tip", hyperlinks["A1"].Tooltip);
            Assert.Equal("'Target Sheet'!B2", hyperlinks["A2"].Target);
            AssertPackageEntriesEqualExcept(
                original,
                rewritten,
                "xl/worksheets/sheet1.bin",
                "xl/worksheets/_rels/sheet1.bin.rels");
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_AddsExternalRelationshipPartToLoadedWorkbook() {
            byte[] original = File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].SetHyperlinkReference(
                1,
                1,
                "../docs/zażółć-rewrite.pdf",
                tooltip: "Added after load");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using (var archive = new ZipArchive(new MemoryStream(rewritten, writable: false), ZipArchiveMode.Read)) {
                Assert.NotNull(archive.GetEntry("xl/worksheets/_rels/sheet1.bin.rels"));
            }
            AssertPackageEntriesEqualExcept(
                original,
                rewritten,
                PartsOfAnEditedCellTable.Append("xl/styles.bin").ToArray());
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            ExcelHyperlinkInfo hyperlink = Assert.Single(reloaded.Sheets[0].GetHyperlinks()).Value;
            Assert.True(hyperlink.IsExternal);
            Assert.Equal("../docs/zażółć-rewrite.pdf", hyperlink.Target);
            Assert.Equal("Added after load", hyperlink.Tooltip);
            ExcelGridCell styledCell = Assert.Single(
                ExcelWorksheetScan.Cells(reloaded.Sheets[0].GetOrCreateSheetData()),
                cell => cell.Reference == "A1");
            uint styleIndex = Assert.IsType<uint>(styledCell.StyleIndex);
            Stylesheet stylesheet = Assert.IsType<Stylesheet>(reloaded.SdkSnapshot().WorkbookPart!.WorkbookStylesPart?.Stylesheet);
            CellFormat hyperlinkFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt(checked((int)styleIndex));
            DocumentFormat.OpenXml.Spreadsheet.Font hyperlinkFont = stylesheet.Fonts!.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>()
                .ElementAt(checked((int)(hyperlinkFormat.FontId?.Value ?? 0U)));
            Assert.NotNull(hyperlinkFont.Underline);
            Assert.Equal("FF0563C1", hyperlinkFont.Color?.Rgb?.Value, ignoreCase: true);
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_InsertsFirstRecordBeforeLateWorksheetMetadata() {
            byte[] original = File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath());
            byte[] withoutPrintMetadata;
            using (var archive = new ZipArchive(new MemoryStream(original, writable: false), ZipArchiveMode.Read)) {
                using Stream worksheetStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/worksheets/sheet1.bin")).Open();
                IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(worksheetStream);
                using var rewrittenPart = new MemoryStream();
                foreach (XlsbRecord record in records) {
                    if (record.Type >= 476 && record.Type <= 480) continue;
                    if (record.Type == 130) XlsbRecordWriter.Write(rewrittenPart, 550, BitConverter.GetBytes(uint.MaxValue)); // BrtDrawing with a NULL RelID
                    XlsbRecordWriter.Write(rewrittenPart, record.Type, record.Data);
                }
                withoutPrintMetadata = PackageEntries.Replace(original, "xl/worksheets/sheet1.bin", rewrittenPart.ToArray(), ignoreCase: true);
            }

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(withoutPrintMetadata, writable: false));
            document.Sheets[0].SetInternalLink(1, 1, "A1", display: "Top", style: false);

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using var rewrittenArchive = new ZipArchive(new MemoryStream(rewritten, writable: false), ZipArchiveMode.Read);
            using Stream rewrittenWorksheet = Assert.IsType<ZipArchiveEntry>(rewrittenArchive.GetEntry("xl/worksheets/sheet1.bin")).Open();
            IReadOnlyList<XlsbRecord> rewrittenRecords = XlsbRecordReader.ReadAll(rewrittenWorksheet);
            Assert.True(
                rewrittenRecords.ToList().FindIndex(record => record.Type == 494)
                < rewrittenRecords.ToList().FindIndex(record => record.Type == 550));
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_RejectsLocationAtBiff12Limit() {
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            document.Sheets[0].SetInternalLink(
                1,
                1,
                new string('L', 2_084),
                display: "Oversized location",
                style: false);

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));

            Assert.Contains("locations shorter than 2,084", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_RejectsTooltipAtBiff12Limit() {
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            document.Sheets[0].SetHyperlinkReference(
                1,
                1,
                "https://example.org/tooltip-limit",
                style: false,
                tooltip: new string('T', 256));

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));

            Assert.Contains("tooltips shorter than 256", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_PreservesUnrelatedRelationshipsAndRemapsCollidingIds() {
            const string relationshipPartName = "xl/worksheets/_rels/sheet1.bin.rels";
            byte[] original = File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath());

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].SetHyperlink(
                1,
                1,
                "https://example.org/collision-safe",
                display: document.Sheets[0].Cell(1, 1).GetValue<string>(),
                style: false,
                tooltip: "Relationship collision");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using (var archive = new ZipArchive(new MemoryStream(rewritten, writable: false), ZipArchiveMode.Read)) {
                ZipArchiveEntry relationshipPart = Assert.IsType<ZipArchiveEntry>(archive.GetEntry(relationshipPartName));
                System.Xml.Linq.XElement[] relationships = System.Xml.Linq.XDocument.Load(relationshipPart.Open())
                    .Descendants()
                    .Where(element => element.Name.LocalName == "Relationship")
                    .ToArray();
                Assert.Contains(relationships, relationship =>
                    (string?)relationship.Attribute("Id") == "rId1"
                    && ((string?)relationship.Attribute("Type"))?.EndsWith("/xlBinaryIndex", StringComparison.Ordinal) == true
                    && (string?)relationship.Attribute("Target") == "binaryIndex1.bin");
                Assert.Contains(relationships, relationship =>
                    (string?)relationship.Attribute("Id") != "rId1"
                    && ((string?)relationship.Attribute("Type"))?.EndsWith("/hyperlink", StringComparison.Ordinal) == true
                    && (string?)relationship.Attribute("Target") == "https://example.org/collision-safe");
                ZipArchiveEntry binaryIndex = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/worksheets/binaryIndex1.bin"));
                Assert.Equal(61, binaryIndex.Length);
            }
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.Equal("https://example.org/collision-safe", Assert.Single(reloaded.Sheets[0].GetHyperlinks()).Value.Target);

            reloaded.Sheets[0].Range("A1:A1").Clear(ExcelClearOptions.Hyperlinks);
            byte[] cleared = reloaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using var clearedArchive = new ZipArchive(new MemoryStream(cleared, writable: false), ZipArchiveMode.Read);
            ZipArchiveEntry clearedRelationshipPart = Assert.IsType<ZipArchiveEntry>(clearedArchive.GetEntry(relationshipPartName));
            System.Xml.Linq.XElement relationship = Assert.Single(
                System.Xml.Linq.XDocument.Load(clearedRelationshipPart.Open()).Descendants(),
                element => element.Name.LocalName == "Relationship");
            Assert.Equal("rId1", (string?)relationship.Attribute("Id"));
            Assert.EndsWith("/xlBinaryIndex", (string?)relationship.Attribute("Type"), StringComparison.Ordinal);
        }

        [Fact]
        public void Xlsb_HyperlinkMutation_RemovesRecordsAndPreservesUnrelatedRelationshipPart() {
            using ExcelDocument document = ExcelDocument.Load(GetHyperlinkExcelGeneratedXlsbFixturePath());
            document.Sheets[0].Range("A1:A2").Clear(ExcelClearOptions.Hyperlinks);

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using (var archive = new ZipArchive(new MemoryStream(rewritten, writable: false), ZipArchiveMode.Read)) {
                ZipArchiveEntry relationshipPart = Assert.IsType<ZipArchiveEntry>(
                    archive.GetEntry("xl/worksheets/_rels/sheet1.bin.rels"));
                System.Xml.Linq.XElement relationship = Assert.Single(
                    System.Xml.Linq.XDocument.Load(relationshipPart.Open()).Descendants(),
                    element => element.Name.LocalName == "Relationship");
                Assert.EndsWith("/xlBinaryIndex", (string?)relationship.Attribute("Type"), StringComparison.Ordinal);
            }
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.Empty(reloaded.Sheets[0].GetHyperlinks());
        }

        [Fact]
        public void Xlsb_HyperlinkReference_RejectsMissingRelationship() {
            byte[] package = File.ReadAllBytes(GetHyperlinkExcelGeneratedXlsbFixturePath());
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            XlsbRecord hyperlink = records.First(record => record.Type == 494 && ReadXlsbTestUInt32(record.Data, 16) > 0U);
            byte[] tampered = (byte[])hyperlink.Data.Clone();
            tampered[20] = (byte)'x';
            tampered[21] = 0;
            byte[] malformed = ReplaceWorksheetRecords(package, records, hyperlink, tampered);

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false)));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("missing or invalid hyperlink relationship", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_HyperlinkImport_RejectsLocationAtBiff12Limit() {
            byte[] package = File.ReadAllBytes(GetHyperlinkExcelGeneratedXlsbFixturePath());
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            XlsbRecord hyperlink = records.First(record => record.Type == 494);
            byte[] malformed = ReplaceWorksheetRecords(
                package,
                records,
                hyperlink,
                RewriteXlsbHyperlinkStrings(hyperlink.Data, location: new string('L', 2_084)));

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false)));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("limit of 2083 characters", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_HyperlinkImport_RejectsTooltipAtBiff12Limit() {
            byte[] package = File.ReadAllBytes(GetHyperlinkExcelGeneratedXlsbFixturePath());
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            XlsbRecord hyperlink = records.First(record => record.Type == 494);
            byte[] malformed = ReplaceWorksheetRecords(
                package,
                records,
                hyperlink,
                RewriteXlsbHyperlinkStrings(hyperlink.Data, tooltip: new string('T', 256)));

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false)));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("limit of 255 characters", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_HyperlinkImport_EnforcesConfiguredLimit() {
            var options = new ExcelLoadOptions {
                MaxHyperlinks = 1
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                ExcelDocument.Load(GetHyperlinkExcelGeneratedXlsbFixturePath(), options));
            Assert.Equal("MaxHyperlinks", exception.LimitName);

            Assert.Contains("limit of 1 worksheet hyperlinks", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_RichFormulaFixture_ProjectsCommonBusinessFormulaTokens() {
            using ExcelDocument document = ExcelDocument.Load(GetRichFormulaExcelGeneratedXlsbFixturePath());

            ExcelSheet sheet = Assert.Single(document.Sheets);
            string[] expected = {
                "IF(A1>5,\"High\",\"Low\")",
                "IFERROR(A1/A2,\"Divide error\")",
                "\"Hello\"&\" \"&\"XLSB\"",
                "ROUND(PI(),2)",
                "SUM(A1:A2)",
                "CHOOSE(2,\"First\",\"Second\",\"Third\")",
                "NA()",
                "(A1+2)*10%"
            };
            for (int row = 1; row <= expected.Length; row++) {
                Assert.Equal(expected[row - 1], sheet.Cell(row, 2).GetValue().Formula);
            }
            Assert.True(sheet.TryGetCellText(1, 2, out string? ifValue));
            Assert.True(sheet.TryGetCellText(2, 2, out string? ifErrorValue));
            Assert.True(sheet.TryGetCellText(3, 2, out string? concatenatedValue));
            Assert.True(sheet.TryGetCellText(6, 2, out string? chooseValue));
            Assert.Equal("High", ifValue);
            Assert.Equal("Divide error", ifErrorValue);
            Assert.Equal("Hello XLSB", concatenatedValue);
            Assert.Equal("Second", chooseValue);
            Assert.DoesNotContain(document.XlsbImportDiagnostics, diagnostic => diagnostic.Code == "xlsb-formula-preserved");
        }

        [Fact]
        public void Xlsb_RichFormulaFixture_NativeRewritePreservesEveryFormulaPayload() {
            byte[] original = File.ReadAllBytes(GetRichFormulaExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].Cell(1, 1).Value(12D);

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.Equal("IF(A1>5,\"High\",\"Low\")", reloaded.Sheets[0].Cell(1, 2).GetValue().Formula);
            Assert.Equal("IFERROR(A1/A2,\"Divide error\")", reloaded.Sheets[0].Cell(2, 2).GetValue().Formula);
            Assert.Equal("CHOOSE(2,\"First\",\"Second\",\"Third\")", reloaded.Sheets[0].Cell(6, 2).GetValue().Formula);
            for (int row = 1; row <= 8; row++) {
                AssertFormulaPayloadEqual(original, rewritten, "xl/worksheets/sheet1.bin", (row, 2));
            }
            AssertPackageEntriesEqualExcept(original, rewritten, PartsOfAnEditedCellTable);
        }

        [Fact]
        public void Xlsb_RichFormulaFixture_ConvertsToXlsxWithFormulaTextAndCachedValues() {
            using ExcelDocument source = ExcelDocument.Load(GetRichFormulaExcelGeneratedXlsbFixturePath());
            using var destination = new MemoryStream();

            source.Save(destination, ExcelFileFormat.Xlsx);

            using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(destination.ToArray(), writable: false));
            ExcelSheet sheet = Assert.Single(converted.Sheets);
            Assert.Equal("IF(A1>5,\"High\",\"Low\")", sheet.Cell(1, 2).GetValue().Formula);
            Assert.Equal("IFERROR(A1/A2,\"Divide error\")", sheet.Cell(2, 2).GetValue().Formula);
            Assert.Equal("\"Hello\"&\" \"&\"XLSB\"", sheet.Cell(3, 2).GetValue().Formula);
            Assert.Equal("CHOOSE(2,\"First\",\"Second\",\"Third\")", sheet.Cell(6, 2).GetValue().Formula);
            Assert.True(sheet.TryGetCellText(2, 2, out string? cachedValue));
            Assert.Equal("Divide error", cachedValue);
        }

        [Fact]
        public void Xlsb_RowSpan_RejectsCellOutsideDeclaredSegmentBounds() {
            byte[] package = File.ReadAllBytes(GetGeometryExcelGeneratedXlsbFixturePath());
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            XlsbRecord row = records.First(record => record.Type == 0 && ReadXlsbTestUInt32(record.Data, 0) == 1U);
            byte[] tamperedRow = (byte[])row.Data.Clone();
            WriteXlsbTestUInt32(tamperedRow, 13, 1U);
            WriteXlsbTestUInt32(tamperedRow, 17, 1U);
            WriteXlsbTestUInt32(tamperedRow, 21, 3U);
            byte[] malformed = ReplaceWorksheetRecords(package, records, row, tamperedRow);

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false)));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("not covered", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_WorkbookReader_RejectsDuplicateCellColumnsWithinRow() {
            byte[] package = File.ReadAllBytes(GetGeometryExcelGeneratedXlsbFixturePath());
            IReadOnlyList<(XlsbRecord Record, (int Row, int Column)? Cell)> worksheetRecords =
                ReadWorksheetRecords(package, "xl/worksheets/sheet1.bin");
            (XlsbRecord Record, (int Row, int Column)? Cell)[] rowCells = worksheetRecords
                .Where(static item => item.Cell.HasValue)
                .GroupBy(static item => item.Cell!.Value.Row)
                .Select(static group => group.Take(2).ToArray())
                .First(static cells => cells.Length == 2);
            byte[] duplicateColumn = (byte[])rowCells[1].Record.Data.Clone();
            WriteXlsbTestUInt32(
                duplicateColumn,
                0,
                checked((uint)rowCells[0].Cell!.Value.Column - 1U));
            byte[] malformed = ReplaceWorksheetRecords(
                package,
                worksheetRecords.Select(static item => item.Record).ToArray(),
                rowCells[1].Record,
                duplicateColumn);

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false)));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("duplicated", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_MergeCollection_EnforcesConfiguredLimitBeforeExpansion() {
            byte[] package = File.ReadAllBytes(GetGeometryExcelGeneratedXlsbFixturePath());
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            XlsbRecord beginMerges = Assert.Single(records, record => record.Type == 177);
            byte[] tamperedBegin = (byte[])beginMerges.Data.Clone();
            WriteXlsbTestUInt32(tamperedBegin, 0, 2U);
            byte[] malformed = ReplaceWorksheetRecords(package, records, beginMerges, tamperedBegin);
            var options = new ExcelLoadOptions {
                MaxMergedRanges = 1
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false), options));
            Assert.Equal("MaxMergedRanges", exception.LimitName);

            Assert.Contains("configured limit of 1", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_CellStyleReference_RejectsMissingCellFormatBeforeProjection() {
            byte[] package = File.ReadAllBytes(GetStyledExcelGeneratedXlsbFixturePath());
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            XlsbRecord firstCell = records.First(record => record.Type >= 1 && record.Type <= 11);
            byte[] tampered = (byte[])firstCell.Data.Clone();
            tampered[4] = 0xFF;
            tampered[5] = 0x00;
            tampered[6] = 0x00;
            tampered[7] = 0x00;

            using var output = new MemoryStream();
            foreach (XlsbRecord record in records) {
                XlsbRecordWriter.Write(output, record.Type, ReferenceEquals(record, firstCell) ? tampered : record.Data);
            }
            byte[] malformed = PackageEntries.Replace(package, "xl/worksheets/sheet1.bin", output.ToArray(), ignoreCase: true);

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
                ExcelDocument.Load(new MemoryStream(malformed, writable: false)));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("missing cell format 255", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_UnmodifiedSource_CopiesByteForByteToNativeTarget() {
            byte[] source = File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath());
            using var input = new MemoryStream(source, writable: false);
            using ExcelDocument document = ExcelDocument.Load(input);

            byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal(source, saved);
            Assert.Equal(ExcelFileFormat.Xlsb, ExcelDocumentLoadRouting.DetectFormat(saved, "copy.xlsb"));
        }

        [Fact]
        public void Xlsb_ModifiedSource_RewritesCellsAndPreservesOtherPackageParts() {
            byte[] original = File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            document.Sheets[0].Cell(2, 2).Value(43);

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal(ExcelFileFormat.Xlsb, ExcelDocumentLoadRouting.DetectFormat(rewritten, "rewritten.xlsb"));
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.True(reloaded.Sheets[0].TryGetCellText(2, 2, out string? value));
            Assert.Equal("43", value);
            AssertPackageEntriesEqualExcept(original, rewritten, PartsOfAnEditedCellTable);
            AssertWorksheetCellRecordsEqualExcept(original, rewritten, "xl/worksheets/sheet1.bin", (2, 2));
        }

        [Fact]
        public void Xlsb_NativeRewrite_PreservesCompleteFormulaPayloadWhenCachedResultChanges() {
            byte[] original = File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath());
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(original, writable: false));
            document.Sheets[0].Cell(3, 2).Value(51D);
            ExcelGridCell formulaCell = Assert.Single(ExcelWorksheetScan.Cells(document.Sheets[0].GetOrCreateSheetData()),
                cell => string.Equals(cell.Reference, "B3", StringComparison.Ordinal));
            Assert.NotNull(formulaCell.CellFormula);

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.True(reloaded.Sheets[0].TryGetCellText(3, 2, out string? cachedValue));
            Assert.Equal("51", cachedValue);
            ExcelGridCell reloadedFormulaCell = Assert.Single(ExcelWorksheetScan.Cells(reloaded.Sheets[0].GetOrCreateSheetData()),
                cell => string.Equals(cell.Reference, "B3", StringComparison.Ordinal));
            Assert.Equal("SUM(B2,8)", reloadedFormulaCell.CellFormula?.Text);
            AssertFormulaPayloadEqual(original, rewritten, "xl/worksheets/sheet1.bin", (3, 2));
        }

        [Fact]
        public void Xlsb_NativeRewrite_EncodesChangedCommonFormula() {
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            document.Sheets[0].Cell(3, 2).Formula("SUM(B2,9)");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.Equal("SUM(B2,9)", reloaded.Sheets[0].Cell(3, 2).GetValue().Formula);
        }

        [Fact]
        public void Xlsb_NativeRewrite_HandlesTextBooleanAndNewRowsAcrossSequentialSaves() {
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(2, 1).Value("Beta");
            sheet.Cell(1, 3).Value(true);
            sheet.Cell(4, 1).Value("New row");

            byte[] first = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            sheet.Cell(2, 2).Value(44);
            byte[] second = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(second, writable: false));
            ExcelSheet reloadedSheet = Assert.Single(reloaded.Sheets);
            Assert.True(reloadedSheet.TryGetCellText(2, 1, out string? a2));
            Assert.True(reloadedSheet.TryGetCellText(1, 3, out string? c1));
            Assert.True(reloadedSheet.TryGetCellText(4, 1, out string? a4));
            Assert.True(reloadedSheet.TryGetCellText(2, 2, out string? b2));
            Assert.Equal("Beta", a2);
            Assert.Equal("1", c1);
            Assert.Equal("New row", a4);
            Assert.Equal("44", b2);
            Assert.NotEqual(first, second);
        }

        [Fact]
        public void Xlsb_NativeRewrite_ExpandsDimensionsAndRebuildsSegmentedRowSpans() {
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(2, 1025).Value("second segment");
            sheet.Cell(4, 1025).Value("new row");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal((0, 3, 0, 1024), ReadWorksheetDimension(rewritten, "xl/worksheets/sheet1.bin"));
            Assert.Equal(new[] { (0, 1), (1024, 1024) }, ReadRowSpans(rewritten, "xl/worksheets/sheet1.bin", 2));
            Assert.Equal(new[] { (1024, 1024) }, ReadRowSpans(rewritten, "xl/worksheets/sheet1.bin", 4));
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.True(reloaded.Sheets[0].TryGetCellText(2, 1025, out string? existingRowValue));
            Assert.True(reloaded.Sheets[0].TryGetCellText(4, 1025, out string? newRowValue));
            Assert.Equal("second segment", existingRowValue);
            Assert.Equal("new row", newRowValue);
        }

        [Fact]
        public void Xlsb_NativeRewrite_UsesExactFirstCellDimensionForEmptySourceSheet() {
            byte[] emptySource = RemoveWorksheetRowsAndCells(File.ReadAllBytes(GetExcelGeneratedXlsbFixturePath()));
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(emptySource, writable: false));
            document.Sheets[0].Cell(3, 3).Value("Only cell");

            byte[] rewritten = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal((2, 2, 2, 2), ReadWorksheetDimension(rewritten, "xl/worksheets/sheet1.bin"));
            Assert.Equal(new[] { (2, 2) }, ReadRowSpans(rewritten, "xl/worksheets/sheet1.bin", 3));
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.True(reloaded.Sheets[0].TryGetCellText(3, 3, out string? value));
            Assert.Equal("Only cell", value);
        }

        [Fact]
        public void Xlsb_UnsupportedMutation_RejectsBeforeWriting() {
            using ExcelDocument document = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            document.Sheets[0].Cell(1, 1).Formula("LAMBDA(x,x+1)(1)");
            using var destination = new MemoryStream();

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.Save(destination, ExcelFileFormat.Xlsb));

            Assert.Contains(exception.Report.Diagnostics, finding => finding.Code == "xlsb-write-formula");
            Assert.Equal(0, destination.Length);
        }

        [Fact]
        public void Xlsb_ProjectedWorkbook_SavesAsValidEditableXlsx() {
            using ExcelDocument source = ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath());
            source.Sheets[0].Cell(2, 2).Value(43);
            using var destination = new MemoryStream();

            source.Save(destination, ExcelFileFormat.Xlsx);
            byte[] xlsx = destination.ToArray();

            Assert.Equal(ExcelFileFormat.Xlsx, ExcelDocumentLoadRouting.DetectFormat(xlsx, "converted.xlsx"));
            using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(xlsx, writable: false));
            Assert.True(converted.Sheets[0].TryGetCellText(2, 2, out string? value));
            Assert.Equal("43", value);
            ExcelGridCell formulaCell = Assert.Single(ExcelWorksheetScan.FormulaCells(converted.Sheets[0].GetOrCreateSheetData()),
                cell => cell.Reference == "B3");
            Assert.Equal("SUM(B2,8)", formulaCell.CellFormula?.Text);
        }

        [Fact]
        public void Xlsb_ImportLimits_BlockCellExpansion() {
            var options = new ExcelLoadOptions {
                MaxCells = 4
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                ExcelDocument.Load(GetExcelGeneratedXlsbFixturePath(), options));
            Assert.Equal("MaxCells", exception.LimitName);

            Assert.Contains("limit of 4 populated cells", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public async Task Xlsb_NewWorkbook_SyncAndAsyncSaveProduceReadableNativePackages() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("XLSB");
            using var synchronousDestination = new MemoryStream();
            using var asynchronousDestination = new MemoryStream();

            document.Save(synchronousDestination, ExcelFileFormat.Xlsb);
            await document.SaveAsync(asynchronousDestination, ExcelFileFormat.Xlsb);

            byte[] synchronous = synchronousDestination.ToArray();
            byte[] asynchronous = asynchronousDestination.ToArray();
            Assert.Equal(ExcelFileFormat.Xlsb, ExcelDocumentLoadRouting.DetectFormat(synchronous, "sync.xlsb"));
            Assert.Equal(ExcelFileFormat.Xlsb, ExcelDocumentLoadRouting.DetectFormat(asynchronous, "async.xlsb"));
            using ExcelDocument syncReloaded = ExcelDocument.Load(new MemoryStream(synchronous, writable: false));
            using ExcelDocument asyncReloaded = ExcelDocument.Load(new MemoryStream(asynchronous, writable: false));
            Assert.True(syncReloaded.Sheets[0].TryGetCellText(1, 1, out string? syncValue));
            Assert.True(asyncReloaded.Sheets[0].TryGetCellText(1, 1, out string? asyncValue));
            Assert.Equal("XLSB", syncValue);
            Assert.Equal("XLSB", asyncValue);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesMultipleSheetsValuesVisibilityAndDimensions() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet values = document.AddSheet("Values");
            values.Cell(2, 2).Value("Text");
            values.Cell(3, 3).Value(42.5D);
            values.Cell(4, 4).Value(true);
            ExcelSheet hidden = document.AddSheet("Hidden Data");
            hidden.Cell(1, 1).Value("Hidden");
            hidden.Hidden(true);

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal((1, 3, 1, 3), ReadWorksheetDimension(package, "xl/worksheets/sheet1.bin"));
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            Assert.Equal(2, reloaded.Sheets.Count);
            Assert.Equal("Values", reloaded.Sheets[0].Name);
            Assert.Equal("Hidden Data", reloaded.Sheets[1].Name);
            Assert.True(reloaded.Sheets[1].Hidden);
            Assert.True(reloaded.Sheets[0].TryGetCellText(2, 2, out string? text));
            Assert.True(reloaded.Sheets[0].TryGetCellText(3, 3, out string? number));
            Assert.True(reloaded.Sheets[0].TryGetCellText(4, 4, out string? boolean));
            Assert.Equal("Text", text);
            Assert.Equal("42.5", number);
            Assert.Equal("1", boolean);
        }

        [Fact]
        public async Task Xlsb_NewWorkbook_StreamsToNonSeekableDestinations() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Streamed").Cell(1, 1).Value("BIFF12");
            using var synchronousDestination = new NonSeekableReadWriteBuffer(Array.Empty<byte>());
            using var asynchronousDestination = new NonSeekableReadWriteBuffer(Array.Empty<byte>());

            document.Save(synchronousDestination, ExcelFileFormat.Xlsb);
            await document.SaveAsync(asynchronousDestination, ExcelFileFormat.Xlsb);

            using ExcelDocument syncReloaded = ExcelDocument.Load(new MemoryStream(synchronousDestination.ToArray(), writable: false));
            using ExcelDocument asyncReloaded = ExcelDocument.Load(new MemoryStream(asynchronousDestination.ToArray(), writable: false));
            Assert.True(syncReloaded.Sheets[0].TryGetCellText(1, 1, out string? syncValue));
            Assert.True(asyncReloaded.Sheets[0].TryGetCellText(1, 1, out string? asyncValue));
            Assert.Equal("BIFF12", syncValue);
            Assert.Equal("BIFF12", asyncValue);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesCommonFormulaTokensAndCachedResults() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Formula");
            sheet.Cell(1, 1).Value(2D);
            sheet.Cell(2, 1).Value(3D);
            sheet.Cell(3, 1).Formula("SUM(A1:A2)");
            sheet.Cell(4, 1).Formula("\"Hello\"&\" \"&\"XLSB\"");
            sheet.Cell(5, 1).Formula("IF(A1>A2,\"High\",\"Low\")");
            sheet.Cell(6, 1).Formula("IFERROR(A1/0,\"Divide error\")");
            sheet.Cell(7, 1).Formula("CHOOSE(2,\"First\",\"Second\",\"Third\")");

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            Assert.Equal("SUM(A1:A2)", reloaded.Sheets[0].Cell(3, 1).GetValue().Formula);
            Assert.Equal("\"Hello\"&\" \"&\"XLSB\"", reloaded.Sheets[0].Cell(4, 1).GetValue().Formula);
            Assert.Equal("IF(A1>A2,\"High\",\"Low\")", reloaded.Sheets[0].Cell(5, 1).GetValue().Formula);
            Assert.Equal("IFERROR(A1/0,\"Divide error\")", reloaded.Sheets[0].Cell(6, 1).GetValue().Formula);
            Assert.Equal("CHOOSE(2,\"First\",\"Second\",\"Third\")", reloaded.Sheets[0].Cell(7, 1).GetValue().Formula);
        }

        [Fact]
        public void Xlsb_NewWorkbook_RejectsUnsupportedFormulaBeforeTouchingDestinationContent() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Formula").Cell(1, 1).Formula("Sheet1!A1");
            byte[] sentinel = Enumerable.Range(0, 64).Select(index => (byte)index).ToArray();
            using var destination = new MemoryStream();
            destination.Write(sentinel, 0, sentinel.Length);

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.Save(destination, ExcelFileFormat.Xlsb));

            Assert.Contains("cannot encode", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(sentinel, destination.ToArray());
        }

        [Fact]
        public void Xlsb_NewWorkbook_FileSaveAdoptsNativeStateForSubsequentRewrites() {
            string path = Path.Combine(Path.GetTempPath(), "officeimo-new-native-" + Guid.NewGuid().ToString("N") + ".xlsb");
            try {
                using (ExcelDocument document = ExcelDocument.Create()) {
                    ExcelSheet sheet = document.AddSheet("Sequential");
                    sheet.Cell(1, 1).Value("First");
                    document.Save(path);
                    Assert.Equal(ExcelFileFormat.Xlsb, document.SourceFormat);

                    sheet.Cell(1, 1).Value("Second");
                    document.Save();
                }

                using ExcelDocument reloaded = ExcelDocument.Load(path);
                Assert.True(reloaded.Sheets[0].TryGetCellText(1, 1, out string? value));
                Assert.Equal("Second", value);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesStylesCustomFormatsAndDates() {
            var date = new DateTime(2024, 2, 29);
            using ExcelDocument document = ExcelDocument.Create();
            document.DateSystem = ExcelDateSystem.NineteenFour;
            ExcelSheet sheet = document.AddSheet("Styled");
            sheet.Cell(1, 1).Value("Heading");
            sheet.Cell(1, 1).Bold();
            sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("#4472C4"));
            sheet.Cell(1, 1).WrapText();
            sheet.Cell(2, 1).Value(date);
            sheet.Cell(3, 1).Value(12.34567D);
            sheet.Cell(3, 1).NumberFormat("0.0000");
            Assert.True(sheet.Cell(1, 1).GetStyle().Bold);

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            Assert.Equal(ExcelDateSystem.NineteenFour, reloaded.DateSystem);
            ExcelSheet reloadedSheet = Assert.Single(reloaded.Sheets);
            ExcelCellStyleInfo heading = reloadedSheet.Cell(1, 1).GetStyle();
            Assert.True(heading.Bold);
            Assert.True(heading.WrapText);
            Assert.Equal("solid", heading.FillPatternToken);
            Assert.Equal(date, AssertCellValue(reloadedSheet, 2, 1).DateTimeValue);
            Assert.Equal("0.0000", reloadedSheet.Cell(3, 1).GetStyle().NumberFormatCode);
            Assert.Contains(reloaded.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!
                .Elements<NumberingFormat>(), format => format.FormatCode?.Value == "0.0000");
        }

        [Theory]
        [InlineData("cell")]
        [InlineData("table")]
        [InlineData("pivot")]
        public void Xlsb_NewWorkbook_RejectsOversizedStyleNamesBeforeEncoding(string target) {
            using ExcelDocument created = ExcelDocument.Create();
            ExcelSheet sheet = created.AddSheet("Styles");
            sheet.Cell(1, 1).Value("Value");
            sheet.Cell(1, 1).Bold();
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, edit => {
                Stylesheet stylesheet = edit.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                stylesheet.TableStyles ??= new TableStyles { Count = 0U };
                string oversized = new string('s', 100_000);
                if (target == "cell") {
                    Assert.Single(stylesheet.CellStyles!.Elements<CellStyle>()).Name = oversized;
                } else if (target == "table") {
                    stylesheet.TableStyles!.DefaultTableStyle = oversized;
                } else {
                    stylesheet.TableStyles!.DefaultPivotStyle = oversized;
                }
            });

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));

            Assert.Contains("style", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesWorksheetGeometry() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Geometry");
            sheet.Cell(1, 1).Value("Merged heading");
            sheet.Cell(5, 4).Value("Extent");
            sheet.DefaultColumnWidth(ExcelColumnWidth.Characters(9D));
            sheet.DefaultRowHeight(OfficeIMO.OfficeLength.Points(18D));
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(20D));
            sheet.ColumnHidden(4, true);
            sheet.ColumnOutline(3, 2, collapsed: true);
            sheet.RowHeight(1, OfficeIMO.OfficeLength.Points(30D));
            sheet.RowHidden(3, true);
            sheet.RowOutline(4, 2, collapsed: true);
            sheet.View.Freeze(topRows: 1, leftColumns: 1);
            sheet.Range("A1:C1").Merge();

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            ExcelSheet result = Assert.Single(reloaded.Sheets);
            Assert.Equal("A1:D5", result.SdkWorksheetPart().Worksheet.GetFirstChild<SheetDimension>()?.Reference?.Value);
            Assert.Equal(ExcelColumnWidth.Characters(9D), result.DefaultColumnWidth);
            Assert.Equal(OfficeIMO.OfficeLength.Points(18D), result.DefaultRowHeight);
            Assert.Equal(30D, (result.GetRowDefinitions().Single(row => row.Index == 1).Height?.ToPoints()));
            Assert.True(result.GetRowDefinitions().Single(row => row.Index == 3).Hidden);
            Assert.Equal((byte)2, result.GetRowDefinitions().Single(row => row.Index == 4).OutlineLevel);
            Assert.True(result.GetRowDefinitions().Single(row => row.Index == 4).Collapsed);
            Assert.Equal(20D, (result.GetColumnDefinitions().Single(column => column.StartIndex == 1).Width?.CharacterCount));
            Assert.True(result.GetColumnDefinitions().Single(column => column.StartIndex == 4).Hidden);
            Assert.Equal((byte)2, result.GetColumnDefinitions().Single(column => column.StartIndex == 3).OutlineLevel);
            Assert.True(result.GetColumnDefinitions().Single(column => column.StartIndex == 3).Collapsed);
            Assert.Equal("A1:C1", Assert.Single(result.GetMergedRanges()).A1Range);
            Pane pane = Assert.IsType<Pane>(result.SdkWorksheetPart().Worksheet
                .GetFirstChild<SheetViews>()?.GetFirstChild<SheetView>()?.GetFirstChild<Pane>());
            Assert.Equal(1D, pane.HorizontalSplit?.Value);
            Assert.Equal(1D, pane.VerticalSplit?.Value);
            Assert.Equal("B2", pane.TopLeftCell?.Value);
            Assert.Equal(PaneStateValues.Frozen, pane.State?.Value);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesExternalAndInternalHyperlinks() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet links = document.AddSheet("Links");
            ExcelSheet target = document.AddSheet("Target Sheet");
            links.SetHyperlink(
                1,
                1,
                "https://example.org/officeimo?source=xlsb&mode=native",
                display: "External link",
                style: false,
                tooltip: "External screen tip");
            links.SetInternalLink(
                2,
                1,
                target,
                "B2",
                display: "Internal link",
                style: false,
                tooltip: "Internal screen tip");
            links.SetHyperlink(
                3,
                1,
                "../docs/zażółć-spec.pdf",
                display: "Relative link",
                style: false,
                tooltip: "Relative screen tip");

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using (var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read)) {
                ZipArchiveEntry relationshipsEntry = Assert.IsType<ZipArchiveEntry>(
                    archive.GetEntry("xl/worksheets/_rels/sheet1.bin.rels"));
                using var reader = new StreamReader(relationshipsEntry.Open());
                string relationshipsXml = reader.ReadToEnd();
                Assert.Contains("TargetMode=\"External\"", relationshipsXml, StringComparison.Ordinal);
                Assert.Contains("source=xlsb&amp;mode=native", relationshipsXml, StringComparison.Ordinal);
                Assert.Contains("../docs/zażółć-spec.pdf", relationshipsXml, StringComparison.Ordinal);
                Assert.Null(archive.GetEntry("xl/worksheets/_rels/sheet2.bin.rels"));
            }

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = reloaded.Sheets[0].GetHyperlinks();
            Assert.Equal(3, hyperlinks.Count);
            Assert.True(hyperlinks["A1"].IsExternal);
            Assert.Equal("https://example.org/officeimo?source=xlsb&mode=native", hyperlinks["A1"].Target);
            Assert.Equal("External screen tip", hyperlinks["A1"].Tooltip);
            Assert.False(hyperlinks["A2"].IsExternal);
            Assert.Equal("'Target Sheet'!B2", hyperlinks["A2"].Target);
            Assert.Equal("Internal screen tip", hyperlinks["A2"].Tooltip);
            Assert.True(hyperlinks["A3"].IsExternal);
            Assert.Equal("../docs/zażółć-spec.pdf", hyperlinks["A3"].Target);
            Assert.Equal("Relative screen tip", hyperlinks["A3"].Tooltip);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesCalculationProperties() {
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("Calculation").Cell(1, 1).Value(1D);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, edit => {
                Workbook workbook = edit.WorkbookPart!.Workbook;
                workbook.RemoveAllChildren<CalculationProperties>();
                workbook.Append(new CalculationProperties {
                    CalculationId = 42U,
                    CalculationMode = CalculateModeValues.AutoNoTable,
                    FullCalculationOnLoad = true,
                    ReferenceMode = ReferenceModeValues.R1C1,
                    Iterate = true,
                    IterateCount = 42U,
                    IterateDelta = 0.0005D,
                    FullPrecision = false,
                    CalculationCompleted = false,
                    CalculationOnSave = false,
                    ConcurrentCalculation = true,
                    ConcurrentManualCount = 4U,
                    ForceFullCalculation = true
                });
            });

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using (var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read)) {
                using Stream workbookStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/workbook.bin")).Open();
                XlsbRecord record = Assert.Single(XlsbRecordReader.ReadAll(workbookStream), item => item.Type == 157);
                Assert.Equal(26, record.Data.Length);
                Assert.Equal(42U, BitConverter.ToUInt32(record.Data, 0));
                Assert.Equal(2U, BitConverter.ToUInt32(record.Data, 4));
                Assert.Equal(42U, BitConverter.ToUInt32(record.Data, 8));
                Assert.Equal(0.0005D, BitConverter.ToDouble(record.Data, 12));
                Assert.Equal(4, BitConverter.ToInt32(record.Data, 20));
                Assert.Equal((ushort)0x01D5, BitConverter.ToUInt16(record.Data, 24));
            }

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            CalculationProperties properties = Assert.IsType<CalculationProperties>(
                reloaded.SdkWorkbookPart().Workbook.GetFirstChild<CalculationProperties>());
            Assert.Equal(42U, properties.CalculationId?.Value);
            Assert.Equal(CalculateModeValues.AutoNoTable, properties.CalculationMode?.Value);
            Assert.True(properties.FullCalculationOnLoad?.Value);
            Assert.Equal(ReferenceModeValues.R1C1, properties.ReferenceMode?.Value);
            Assert.True(properties.Iterate?.Value);
            Assert.Equal(42U, properties.IterateCount?.Value);
            Assert.Equal(0.0005D, properties.IterateDelta?.Value);
            Assert.False(properties.FullPrecision?.Value);
            Assert.False(properties.CalculationCompleted?.Value);
            Assert.False(properties.CalculationOnSave?.Value);
            Assert.True(properties.ConcurrentCalculation?.Value);
            Assert.Equal(4U, properties.ConcurrentManualCount?.Value);
            Assert.True(properties.ForceFullCalculation?.Value);
        }

        private static bool XlsbMarkupTrue(string? value) => value == "1" || value == "true";

        private static List<OfficeIMO.OpenXml.Internal.OfficeXmlNode> XlsbWorkbookChildren(OfficeIMO.OpenXml.Internal.OfficeXmlNode parent, string localName) {
            var children = new List<OfficeIMO.OpenXml.Internal.OfficeXmlNode>();
            foreach (OfficeIMO.OpenXml.Internal.OfficeXmlNode child in parent.Children()) {
                if (child.LocalName == localName) children.Add(child);
            }
            return children;
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesClassicWorkbookProtection() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Protected").Cell(1, 1).Value("Locked structure");
            document.ProtectWorkbook(new ExcelWorkbookProtectionOptions {
                ProtectStructure = true,
                ProtectWindows = true,
                LegacyPasswordHash = "CAFE"
            });
            // The public protection API has no revision lock; state it in the workbook markup.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode protection = Assert.Single(
                XlsbWorkbookChildren(document.WorkbookPartRoot.Root, "workbookProtection"));
            protection.SetAttribute("lockRevision", "1");
            protection.SetAttribute("revisionsPassword", "BEEF");

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using (var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read)) {
                using Stream workbookStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/workbook.bin")).Open();
                XlsbRecord record = Assert.Single(XlsbRecordReader.ReadAll(workbookStream), item => item.Type == 534);
                Assert.Equal(new byte[] { 0xFE, 0xCA, 0xEF, 0xBE, 0x07, 0x00 }, record.Data);
            }

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            Assert.True(reloaded.IsWorkbookProtected);
            // Read the engine's own workbook markup: a saved copy of a loaded XLSB would block its native rewrite.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode result = Assert.Single(
                XlsbWorkbookChildren(reloaded.WorkbookPartRoot.Root, "workbookProtection"));
            Assert.Equal("CAFE", result.Attribute("workbookPassword"));
            Assert.Equal("BEEF", result.Attribute("revisionsPassword"));
            Assert.True(XlsbMarkupTrue(result.Attribute("lockStructure")));
            Assert.True(XlsbMarkupTrue(result.Attribute("lockWindows")));
            Assert.True(XlsbMarkupTrue(result.Attribute("lockRevision")));

            reloaded.Sheets[0].Cell(1, 1).Value("Updated under protection");
            byte[] rewritten = reloaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using (var archive = new ZipArchive(new MemoryStream(rewritten, writable: false), ZipArchiveMode.Read)) {
                using Stream workbookStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/workbook.bin")).Open();
                XlsbRecord record = Assert.Single(XlsbRecordReader.ReadAll(workbookStream), item => item.Type == 534);
                Assert.Equal(new byte[] { 0xFE, 0xCA, 0xEF, 0xBE, 0x07, 0x00 }, record.Data);
            }
            using ExcelDocument rewrittenDocument = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.True(rewrittenDocument.IsWorkbookProtected);
            Assert.True(rewrittenDocument.Sheets[0].TryGetCellText(1, 1, out string? rewrittenValue));
            Assert.Equal("Updated under protection", rewrittenValue);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesAndProjectsDefinedNamesAndPrintRanges() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet data = document.AddSheet("Data Sheet");
            document.AddSheet("Summary");
            document.SetNamedRange("RevenueData", "'Data Sheet'!A1:B3", save: false, hidden: true);
            data.SetNamedRange("LocalCell", "C2", save: false);
            data.PageSetup.PrintArea = "A1:C10";
            data.PageSetup.PrintTitles(firstRow: 1, lastRow: 2, firstColumn: 1, lastColumn: 1);
            // The public name API has no comment setter; state it in the workbook markup.
            Assert.Single(
                XlsbWorkbookChildren(Assert.Single(XlsbWorkbookChildren(document.WorkbookPartRoot.Root, "definedNames")), "definedName"),
                name => name.Attribute("name") == "RevenueData").SetAttribute("comment", "Projected from BIFF12");

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using (var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read)) {
                using Stream workbookStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/workbook.bin")).Open();
                IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(workbookStream);
                Assert.Equal(4, records.Count(record => record.Type == 39));
                Assert.Single(records, record => record.Type == 353);
                Assert.Single(records, record => record.Type == 357);
                XlsbRecord externSheet = Assert.Single(records, record => record.Type == 362);
                Assert.Single(records, record => record.Type == 354);
                Assert.True(
                    records.ToList().FindIndex(record => record.Type == 353)
                    < records.ToList().FindIndex(record => record.Type == 39));
                Assert.Equal(4U, BitConverter.ToUInt32(externSheet.Data, 0));
                Assert.Equal(-2, BitConverter.ToInt32(externSheet.Data, 8));
                Assert.Equal(-2, BitConverter.ToInt32(externSheet.Data, 12));
                Assert.Equal(-1, BitConverter.ToInt32(externSheet.Data, 20));
                Assert.Equal(-1, BitConverter.ToInt32(externSheet.Data, 24));
                Assert.Equal(0, BitConverter.ToInt32(externSheet.Data, 32));
                Assert.Equal(0, BitConverter.ToInt32(externSheet.Data, 36));
                Assert.Equal(1, BitConverter.ToInt32(externSheet.Data, 44));
                Assert.Equal(1, BitConverter.ToInt32(externSheet.Data, 48));
                XlsbRecord firstName = Assert.Single(records, record =>
                    record.Type == 39 && BitConverter.ToUInt32(record.Data, 0) == 0x00000001U);
                int formulaOffset = 17 + "RevenueData".Length * 2;
                Assert.Equal((byte)0x3B, firstName.Data[formulaOffset]);
                Assert.Equal((ushort)2, BitConverter.ToUInt16(firstName.Data, formulaOffset + 1));
            }

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            ExcelSheet reloadedData = Assert.Single(reloaded.Sheets, sheet => sheet.Name == "Data Sheet");
            Assert.Equal("'Data Sheet'!$A$1:$B$3", reloaded.GetNamedRangeText("RevenueData"));
            Assert.Equal("$C$2", reloadedData.GetNamedRangeText("LocalCell"));
            Assert.Equal("$A$1:$C$10", reloadedData.PageSetup.PrintArea);
            ExcelPrintTitles titles = reloadedData.PageSetup.PrintTitles;
            Assert.Equal(1, titles.FirstRow);
            Assert.Equal(2, titles.LastRow);
            Assert.Equal(1, titles.FirstColumn);
            Assert.Equal(1, titles.LastColumn);
            // Read the engine's own workbook markup: a saved copy of a loaded XLSB would block its native rewrite.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode projectedRevenueName = Assert.Single(
                XlsbWorkbookChildren(Assert.Single(XlsbWorkbookChildren(reloaded.WorkbookPartRoot.Root, "definedNames")), "definedName"),
                name => name.Attribute("name") == "RevenueData");
            Assert.True(XlsbMarkupTrue(projectedRevenueName.Attribute("hidden")));
            Assert.Equal("Projected from BIFF12", projectedRevenueName.Attribute("comment"));

            reloadedData.Cell(1, 1).Value("Edited with names preserved");
            byte[] rewritten = reloaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using ExcelDocument rewrittenDocument = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.Equal("'Data Sheet'!$A$1:$B$3", rewrittenDocument.GetNamedRangeText("RevenueData"));
            Assert.Equal("$A$1:$C$10", rewrittenDocument.Sheets[0].PageSetup.PrintArea);
        }

        [Fact]
        public void Xlsb_NewWorkbook_WritesAndProjectsCommonWorksheetMetadata() {
            using ExcelDocument created = ExcelDocument.Create();
            ExcelSheet sheet = created.AddSheet("Report");
            sheet.Cell(1, 1).Value("Status");
            sheet.Cell(1, 2).Value("Amount");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12.5D);
            sheet.Cell(3, 1).Value("Closed");
            sheet.Cell(3, 2).Value(8D);
            sheet.Range("A1:B3").AutoFilter().Column(0U).Equals(new[] { "Open", "Closed" });
            sheet.Protect(new ExcelSheetProtectionOptions {
                LegacyPasswordHash = "CAFE",
                AllowSelectLockedCells = true,
                AllowSelectUnlockedCells = true,
                AllowSort = true,
                AllowAutoFilter = true,
                ProtectObjects = true,
                ProtectScenarios = false
            });
            sheet.PageSetup.PrintGridLines = true; sheet.PageSetup.PrintHeadings = true; sheet.PageSetup.HorizontalCentered = true; sheet.PageSetup.VerticalCentered = false;
            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.35D), OfficeLength.Inches(0.45D), OfficeLength.Inches(0.55D), OfficeLength.Inches(0.2D), OfficeLength.Inches(0.3D));
            sheet.PageSetup.FitToWidth = 1U; sheet.PageSetup.FitToHeight = 0U; sheet.PageSetup.Scale = 80U; sheet.PageSetup.PageOrder = ExcelPageOrder.OverThenDown; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
            sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
            sheet.TabColor(global::OfficeIMO.OfficeColor.Parse("336699"));
            sheet.OutlineSummary(summaryBelow: false, summaryRight: true);
            using ExcelDocument document = EditSheetPartAndLoad(created, "Report", part => {
                SheetProperties properties = Assert.IsType<SheetProperties>(
                    part.Worksheet.GetFirstChild<SheetProperties>());
                properties.CodeName = "ReportSheet";
                properties.Published = true;
                PageSetup setup = Assert.IsType<PageSetup>(part.Worksheet.GetFirstChild<PageSetup>());
                setup.HorizontalDpi = 300U;
                setup.VerticalDpi = 600U;
                setup.Copies = 2U;
                setup.FirstPageNumber = 3U;
                setup.UseFirstPageNumber = true;
                setup.BlackAndWhite = true;
                setup.Draft = true;
                setup.CellComments = CellCommentsValues.AtEnd;
                setup.Errors = PrintErrorValues.Dash;
            });
            sheet = document["Report"];
            sheet.PageSetup.Header.Left.Text = "Quarterly";
            sheet.PageSetup.Header.Center.Text = "Report";
            sheet.PageSetup.Footer.Right.Text = "Page &P of &N";
            sheet.PageSetup.AlignHeaderFooterWithMargins = true;
            sheet.PageSetup.ScaleHeaderFooterWithDocument = true;
            // Writing first-page and even-page text turns those variants on without copying the running text.
            sheet.PageSetup.FirstPageHeader.Center.Text = "First page";
            sheet.PageSetup.FirstPageFooter.Center.Text = "Confidential";
            sheet.PageSetup.EvenPageHeader.Center.Text = "Even page";
            sheet.PageSetup.EvenPageFooter.Right.Text = "Page &P";

            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using (var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read)) {
                using Stream workbookStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/workbook.bin")).Open();
                IReadOnlyList<XlsbRecord> workbookRecords = XlsbRecordReader.ReadAll(workbookStream);
                XlsbRecord filterDatabaseName = Assert.Single(workbookRecords, record =>
                    record.Type == 39 && BitConverter.ToUInt32(record.Data, 0) == 0x00000021U);
                Assert.NotEmpty(filterDatabaseName.Data);

                using Stream worksheetStream = Assert.IsType<ZipArchiveEntry>(archive.GetEntry("xl/worksheets/sheet1.bin")).Open();
                IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(worksheetStream);
                XlsbRecord protection = Assert.Single(records, record => record.Type == 535);
                Assert.Equal(66, protection.Data.Length);
                Assert.Equal((ushort)0xCAFE, BitConverter.ToUInt16(protection.Data, 0));
                Assert.Equal(1U, BitConverter.ToUInt32(protection.Data, 2));
                Assert.Equal(0U, BitConverter.ToUInt32(protection.Data, 6));
                Assert.Equal(1U, BitConverter.ToUInt32(protection.Data, 10));
                Assert.Single(records, record => record.Type == 161);
                Assert.Single(records, record => record.Type == 162);
                Assert.Single(records, record => record.Type == 163);
                Assert.Single(records, record => record.Type == 165);
                Assert.Equal(2, records.Count(record => record.Type == 167));
                Assert.Single(records, record => record.Type == 166);
                Assert.Single(records, record => record.Type == 164);
                XlsbRecord printOptions = Assert.Single(records, record => record.Type == 477);
                Assert.Equal((ushort)0x000D, BitConverter.ToUInt16(printOptions.Data, 0));
                XlsbRecord margins = Assert.Single(records, record => record.Type == 476);
                Assert.Equal(0.25D, BitConverter.ToDouble(margins.Data, 0));
                Assert.Equal(0.3D, BitConverter.ToDouble(margins.Data, 40));
                XlsbRecord worksheetProperties = Assert.Single(records, record => record.Type == 147);
                uint worksheetFlags = (uint)(worksheetProperties.Data[0]
                    | (worksheetProperties.Data[1] << 8)
                    | (worksheetProperties.Data[2] << 16));
                Assert.Equal(0x000008U, worksheetFlags & 0x000008U);
                Assert.Equal(0U, worksheetFlags & 0x000040U);
                Assert.Equal(0x000080U, worksheetFlags & 0x000080U);
                Assert.Equal(0x000100U, worksheetFlags & 0x000100U);
                Assert.Equal(0x000400U, worksheetFlags & 0x000400U);
                Assert.Equal(0x020000U, worksheetFlags & 0x020000U);
                Assert.Equal((byte)0x05, worksheetProperties.Data[3]);
                Assert.Equal(new byte[] { 0x33, 0x66, 0x99, 0xFF }, worksheetProperties.Data.Skip(7).Take(4));
                XlsbRecord pageSetup = Assert.Single(records, record => record.Type == 478);
                Assert.Equal(38, pageSetup.Data.Length);
                Assert.Equal(1U, BitConverter.ToUInt32(pageSetup.Data, 0));
                Assert.Equal(80U, BitConverter.ToUInt32(pageSetup.Data, 4));
                Assert.Equal(300U, BitConverter.ToUInt32(pageSetup.Data, 8));
                Assert.Equal(600U, BitConverter.ToUInt32(pageSetup.Data, 12));
                Assert.Equal(2U, BitConverter.ToUInt32(pageSetup.Data, 16));
                Assert.Equal(3, BitConverter.ToInt32(pageSetup.Data, 20));
                Assert.Equal((ushort)0x05BB, BitConverter.ToUInt16(pageSetup.Data, 32));
                Assert.Equal(uint.MaxValue, BitConverter.ToUInt32(pageSetup.Data, 34));
                XlsbRecord headerFooter = Assert.Single(records, record => record.Type == 479);
                Assert.Equal((ushort)0x000F, BitConverter.ToUInt16(headerFooter.Data, 0));
                Assert.Single(records, record => record.Type == 480);
            }

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(package, writable: false));
            ExcelSheet reloadedSheet = Assert.Single(reloaded.Sheets);
            Assert.True(reloadedSheet.IsProtected);
            SheetProtection reloadedProtection = Assert.IsType<SheetProtection>(
                reloadedSheet.SdkWorksheetPart().Worksheet.GetFirstChild<SheetProtection>());
            Assert.Equal("CAFE", reloadedProtection.Password?.Value);
            Assert.True(reloadedProtection.Objects?.Value);
            Assert.False(reloadedProtection.Scenarios?.Value);
            Assert.False(reloadedProtection.Sort?.Value);
            Assert.False(reloadedProtection.AutoFilter?.Value);

            AutoFilter reloadedFilter = Assert.IsType<AutoFilter>(
                reloadedSheet.SdkWorksheetPart().Worksheet.GetFirstChild<AutoFilter>());
            Assert.Equal("A1:B3", reloadedFilter.Reference?.Value);
            Filters reloadedFilters = Assert.IsType<Filters>(Assert.Single(reloadedFilter.Elements<FilterColumn>()).GetFirstChild<Filters>());
            Assert.Equal(new[] { "Open", "Closed" }, reloadedFilters.Elements<Filter>().Select(filter => filter.Val?.Value));
            Assert.Contains(
                reloaded.SdkWorkbookPart().Workbook.DefinedNames!.Elements<DefinedName>(),
                name => name.Name?.Value == "_FilterDatabase"
                    && name.LocalSheetId?.Value == 0U
                    && name.Text == "'Report'!$A$1:$B$3");

            ExcelSheetPageSetup projectedPrintOptions = reloadedSheet.PageSetup;
            Assert.True(projectedPrintOptions.PrintGridLines);
            Assert.True(projectedPrintOptions.PrintHeadings);
            Assert.True(projectedPrintOptions.HorizontalCentered);
            Assert.False(projectedPrintOptions.VerticalCentered);
            PageMargins projectedMargins = Assert.IsType<PageMargins>(
                reloadedSheet.SdkWorksheetPart().Worksheet.GetFirstChild<PageMargins>());
            Assert.Equal(0.25D, projectedMargins.Left!.Value);
            Assert.Equal(0.3D, projectedMargins.Footer?.Value);
            SheetProperties projectedProperties = Assert.IsType<SheetProperties>(
                reloadedSheet.SdkWorksheetPart().Worksheet.GetFirstChild<SheetProperties>());
            Assert.Equal("ReportSheet", projectedProperties.CodeName?.Value);
            Assert.True(projectedProperties.Published?.Value);
            Assert.Equal("FF336699", projectedProperties.TabColor?.Rgb?.Value);
            Assert.False(projectedProperties.GetFirstChild<OutlineProperties>()?.SummaryBelow?.Value);
            Assert.True(projectedProperties.GetFirstChild<OutlineProperties>()?.SummaryRight?.Value);
            Assert.True(projectedProperties.GetFirstChild<PageSetupProperties>()?.FitToPage?.Value);
            PageSetup projectedSetup = Assert.IsType<PageSetup>(
                reloadedSheet.SdkWorksheetPart().Worksheet.GetFirstChild<PageSetup>());
            Assert.Equal(ExcelPaperSize.Letter, (ExcelPaperSize)projectedSetup.PaperSize!.Value);
            Assert.Equal(80U, projectedSetup.Scale?.Value);
            Assert.Equal(OrientationValues.Landscape, projectedSetup.Orientation?.Value);
            Assert.Equal(PageOrderValues.OverThenDown, projectedSetup.PageOrder?.Value);
            Assert.Equal(CellCommentsValues.AtEnd, projectedSetup.CellComments?.Value);
            Assert.Equal(PrintErrorValues.Dash, projectedSetup.Errors?.Value);
            Assert.Equal(3U, projectedSetup.FirstPageNumber?.Value);
            HeaderFooter projectedHeaderFooter = Assert.IsType<HeaderFooter>(
                reloadedSheet.SdkWorksheetPart().Worksheet.GetFirstChild<HeaderFooter>());
            Assert.Equal("&LQuarterly&CReport", projectedHeaderFooter.OddHeader?.Text);
            Assert.Equal("&CFirst page", projectedHeaderFooter.FirstHeader?.Text);
            Assert.Equal("&CEven page", projectedHeaderFooter.EvenHeader?.Text);
            Assert.Equal("&RPage &P of &N", projectedHeaderFooter.OddFooter?.Text);

            reloadedSheet.Cell(2, 2).Value(13.5D);
            byte[] rewritten = reloaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            using ExcelDocument rewrittenDocument = ExcelDocument.Load(new MemoryStream(rewritten, writable: false));
            Assert.True(rewrittenDocument.Sheets[0].IsProtected);
            Assert.Equal("A1:B3", rewrittenDocument.Sheets[0].SdkWorksheetPart().Worksheet.GetFirstChild<AutoFilter>()?.Reference?.Value);
            Assert.Equal(0.25D, rewrittenDocument.Sheets[0].SdkWorksheetPart().Worksheet.GetFirstChild<PageMargins>()?.Left?.Value);
            Assert.Equal("ReportSheet", rewrittenDocument.Sheets[0].SdkWorksheetPart().Worksheet.GetFirstChild<SheetProperties>()?.CodeName?.Value);
            Assert.Equal(80U, rewrittenDocument.Sheets[0].SdkWorksheetPart().Worksheet.GetFirstChild<PageSetup>()?.Scale?.Value);
            Assert.Equal("&CFirst page", rewrittenDocument.Sheets[0].SdkWorksheetPart().Worksheet.GetFirstChild<HeaderFooter>()?.FirstHeader?.Text);
        }

        private static byte[] CreateMinimalXlsbPackage() {
            byte[] workbookRecords = {
                0x83, 0x01, 0x00,
                0x84, 0x01, 0x00
            };

            using var package = new MemoryStream();
            using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true)) {
                PackageEntries.Add(
                    archive,
                    "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"bin\" ContentType=\"application/vnd.ms-excel.sheet.binary.macroEnabled.main\"/>" +
                    "</Types>");
                PackageEntries.Add(
                    archive,
                    "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.bin\"/>" +
                    "</Relationships>");
                PackageEntries.Add(archive, "xl/workbook.bin", workbookRecords);
            }

            return package.ToArray();
        }

        private static string GetExcelGeneratedXlsbFixturePath() {
            return Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "basic-values-formula.xlsb");
        }

        private static string GetStyledExcelGeneratedXlsbFixturePath() {
            return Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "styles-dates-formulas.xlsb");
        }

        private static string GetGeometryExcelGeneratedXlsbFixturePath() {
            return Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "worksheet-geometry.xlsb");
        }

        private static string GetHyperlinkExcelGeneratedXlsbFixturePath() {
            return Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "hyperlinks.xlsb");
        }

        private static string GetRichFormulaExcelGeneratedXlsbFixturePath() {
            return Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "XlsbCorpus",
                "excel-generated",
                "formulas-rich.xlsb");
        }

        private static void AssertColumn(
            Column column,
            uint first,
            uint last,
            double width,
            bool hidden,
            byte outlineLevel,
            bool collapsed) {
            Assert.Equal(first, column.Min?.Value);
            Assert.Equal(last, column.Max?.Value);
            Assert.Equal(width, column.Width?.Value);
            Assert.Equal(hidden, column.Hidden?.Value == true);
            Assert.Equal(outlineLevel, column.OutlineLevel?.Value ?? 0);
            Assert.Equal(collapsed, column.Collapsed?.Value == true);
        }

        private static ExcelNativeCellValueInfo AssertCellValue(ExcelSheet sheet, int row, int column) {
            Assert.True(sheet.TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? value));
            return Assert.IsType<ExcelNativeCellValueInfo>(value);
        }

        // The index of the first sheet holds byte offsets of its cells, so it goes when one of them changes.
        internal static readonly string[] PartsOfAnEditedCellTable = {
            "xl/worksheets/sheet1.bin", "xl/worksheets/binaryIndex1.bin", "xl/worksheets/_rels/sheet1.bin.rels", "[Content_Types].xml"
        };

        private static void AssertPackageEntriesEqualExcept(
            byte[] expectedPackage,
            byte[] actualPackage,
            params string[] excludedEntries) {
            var excluded = new HashSet<string>(excludedEntries, StringComparer.OrdinalIgnoreCase);
            using var expectedStream = new MemoryStream(expectedPackage, writable: false);
            using var actualStream = new MemoryStream(actualPackage, writable: false);
            using var expectedArchive = new ZipArchive(expectedStream, ZipArchiveMode.Read, leaveOpen: false);
            using var actualArchive = new ZipArchive(actualStream, ZipArchiveMode.Read, leaveOpen: false);
            string[] expectedNames = expectedArchive.Entries.Select(entry => entry.FullName).Where(name => !excluded.Contains(name)).OrderBy(name => name, StringComparer.Ordinal).ToArray();
            string[] actualNames = actualArchive.Entries.Select(entry => entry.FullName).Where(name => !excluded.Contains(name)).OrderBy(name => name, StringComparer.Ordinal).ToArray();
            Assert.Equal(expectedNames, actualNames);

            foreach (ZipArchiveEntry expectedEntry in expectedArchive.Entries.Where(entry => !excluded.Contains(entry.FullName))) {
                ZipArchiveEntry actualEntry = Assert.Single(
                    actualArchive.Entries,
                    entry => string.Equals(entry.FullName, expectedEntry.FullName, StringComparison.OrdinalIgnoreCase));
                using Stream expected = expectedEntry.Open();
                using Stream actual = actualEntry.Open();
                using var expectedBytes = new MemoryStream();
                using var actualBytes = new MemoryStream();
                expected.CopyTo(expectedBytes);
                actual.CopyTo(actualBytes);
                Assert.Equal(expectedBytes.ToArray(), actualBytes.ToArray());
            }
        }

        private static void AssertWorksheetCellRecordsEqualExcept(
            byte[] expectedPackage,
            byte[] actualPackage,
            string partName,
            params (int Row, int Column)[] excludedCells) {
            var excluded = new HashSet<(int Row, int Column)>(excludedCells);
            IReadOnlyDictionary<(int Row, int Column), XlsbRecord> expected = ReadWorksheetCellRecords(expectedPackage, partName);
            IReadOnlyDictionary<(int Row, int Column), XlsbRecord> actual = ReadWorksheetCellRecords(actualPackage, partName);
            Assert.Equal(expected.Keys.OrderBy(key => key), actual.Keys.OrderBy(key => key));

            foreach (KeyValuePair<(int Row, int Column), XlsbRecord> pair in expected) {
                if (excluded.Contains(pair.Key)) continue;
                Assert.Equal(pair.Value.Type, actual[pair.Key].Type);
                Assert.Equal(pair.Value.Data, actual[pair.Key].Data);
            }
        }

        private static void AssertWorksheetRecordsEqualExceptCells(
            byte[] expectedPackage,
            byte[] actualPackage,
            string partName,
            params (int Row, int Column)[] excludedCells) {
            var excluded = new HashSet<(int Row, int Column)>(excludedCells);
            IReadOnlyList<(XlsbRecord Record, (int Row, int Column)? Cell)> expected = ReadWorksheetRecords(expectedPackage, partName);
            IReadOnlyList<(XlsbRecord Record, (int Row, int Column)? Cell)> actual = ReadWorksheetRecords(actualPackage, partName);
            Assert.Equal(expected.Count, actual.Count);
            for (int index = 0; index < expected.Count; index++) {
                Assert.Equal(expected[index].Cell, actual[index].Cell);
                if (expected[index].Cell.HasValue && excluded.Contains(expected[index].Cell!.Value)) continue;
                Assert.Equal(expected[index].Record.Type, actual[index].Record.Type);
                Assert.True(
                    expected[index].Record.Data.SequenceEqual(actual[index].Record.Data),
                    $"Worksheet record {index} (type {expected[index].Record.Type}, cell {expected[index].Cell}) changed unexpectedly. " +
                    $"Expected {BitConverter.ToString(expected[index].Record.Data).Replace("-", string.Empty)}, " +
                    $"actual {BitConverter.ToString(actual[index].Record.Data).Replace("-", string.Empty)}.");
            }
        }

        private static IReadOnlyList<(XlsbRecord Record, (int Row, int Column)? Cell)> ReadWorksheetRecords(
            byte[] package,
            string partName) {
            using var part = new MemoryStream(PackageEntries.ReadBytes(package, partName, ignoreCase: true), writable: false);
            var result = new List<(XlsbRecord Record, (int Row, int Column)? Cell)>();
            int row = -1;
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(part)) {
                if (record.Type == 0) {
                    row = checked((int)ReadXlsbTestUInt32(record.Data, 0) + 1);
                    result.Add((record, null));
                } else if ((record.Type >= 1 && record.Type <= 11) || record.Type == 62) {
                    int column = checked((int)ReadXlsbTestUInt32(record.Data, 0) + 1);
                    result.Add((record, (row, column)));
                } else {
                    result.Add((record, null));
                }
            }
            return result.AsReadOnly();
        }

        private static byte[] ReplaceWorksheetRecords(
            byte[] package,
            IReadOnlyList<XlsbRecord> records,
            XlsbRecord target,
            byte[] replacementData) {
            using var output = new MemoryStream();
            foreach (XlsbRecord record in records) {
                XlsbRecordWriter.Write(output, record.Type, ReferenceEquals(record, target) ? replacementData : record.Data);
            }
            return PackageEntries.Replace(package, "xl/worksheets/sheet1.bin", output.ToArray(), ignoreCase: true);
        }

        private static byte[] RewriteXlsbHyperlinkStrings(
            byte[] data,
            string? location = null,
            string? tooltip = null) {
            var cursor = new XlsbBinaryCursor(data);
            byte[] range = cursor.ReadBytes(16);
            string relationshipId = cursor.ReadWideString(1_000_000);
            string sourceLocation = cursor.ReadWideString(1_000_000);
            string sourceTooltip = cursor.ReadWideString(1_000_000);
            string display = cursor.ReadWideString(1_000_000);

            using var output = new MemoryStream();
            output.Write(range, 0, range.Length);
            WriteXlsbTestWideString(output, relationshipId);
            WriteXlsbTestWideString(output, location ?? sourceLocation);
            WriteXlsbTestWideString(output, tooltip ?? sourceTooltip);
            WriteXlsbTestWideString(output, display);
            return output.ToArray();
        }

        private static void WriteXlsbTestWideString(Stream output, string value) {
            byte[] count = new byte[4];
            WriteXlsbTestUInt32(count, 0, checked((uint)value.Length));
            output.Write(count, 0, count.Length);
            byte[] text = System.Text.Encoding.Unicode.GetBytes(value);
            output.Write(text, 0, text.Length);
        }

        private static byte[] RemoveWorksheetRowsAndCells(byte[] package) {
            byte[] worksheet = PackageEntries.ReadBytes(package, "xl/worksheets/sheet1.bin", ignoreCase: true);
            using var input = new MemoryStream(worksheet, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            using var output = new MemoryStream();
            foreach (XlsbRecord record in records) {
                if (record.Type == 0 || (record.Type >= 1 && record.Type <= 11) || record.Type == 62) continue;
                XlsbRecordWriter.Write(output, record.Type, record.Type == 148 ? new byte[16] : record.Data);
            }
            return PackageEntries.Replace(package, "xl/worksheets/sheet1.bin", output.ToArray(), ignoreCase: true);
        }

        private static uint ReadXlsbTestUInt32(byte[] data, int offset) {
            return (uint)(data[offset]
                | (data[offset + 1] << 8)
                | (data[offset + 2] << 16)
                | (data[offset + 3] << 24));
        }

        private static void WriteXlsbTestUInt32(byte[] data, int offset, uint value) {
            data[offset] = (byte)value;
            data[offset + 1] = (byte)(value >> 8);
            data[offset + 2] = (byte)(value >> 16);
            data[offset + 3] = (byte)(value >> 24);
        }

        private static void AssertFormulaPayloadEqual(
            byte[] expectedPackage,
            byte[] actualPackage,
            string partName,
            (int Row, int Column) cell) {
            XlsbRecord expected = ReadWorksheetCellRecords(expectedPackage, partName)[cell];
            XlsbRecord actual = ReadWorksheetCellRecords(actualPackage, partName)[cell];
            Assert.Equal(expected.Type, actual.Type);
            int cachedValueSize = expected.Type == 9 ? 8 : expected.Type == 8 ? ReadWideStringSize(expected.Data, 8) : 1;
            int formulaOffset = 8 + cachedValueSize;
            Assert.Equal(expected.Data.Skip(formulaOffset), actual.Data.Skip(formulaOffset));
        }

        private static int ReadWideStringSize(byte[] data, int offset) {
            uint characters = (uint)(data[offset]
                | (data[offset + 1] << 8)
                | (data[offset + 2] << 16)
                | (data[offset + 3] << 24));
            return checked(4 + (int)characters * 2);
        }

        private static IReadOnlyDictionary<(int Row, int Column), XlsbRecord> ReadWorksheetCellRecords(
            byte[] package,
            string partName) {
            using var packageStream = new MemoryStream(package, writable: false);
            using var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, leaveOpen: false);
            ZipArchiveEntry entry = Assert.Single(archive.Entries,
                candidate => string.Equals(candidate.FullName, partName, StringComparison.OrdinalIgnoreCase));
            using Stream part = entry.Open();
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(part);
            var cells = new Dictionary<(int Row, int Column), XlsbRecord>();
            int row = -1;
            foreach (XlsbRecord record in records) {
                if (record.Type == 0) {
                    var cursor = new XlsbBinaryCursor(record.Data);
                    row = checked(cursor.ReadInt32() + 1);
                } else if ((record.Type >= 1 && record.Type <= 11) || record.Type == 62) {
                    var cursor = new XlsbBinaryCursor(record.Data);
                    int column = checked(cursor.ReadInt32() + 1);
                    cells.Add((row, column), record);
                }
            }

            return cells;
        }

        private static (int FirstRow, int LastRow, int FirstColumn, int LastColumn) ReadWorksheetDimension(
            byte[] package,
            string partName) {
            using var part = new MemoryStream(PackageEntries.ReadBytes(package, partName, ignoreCase: true), writable: false);
            XlsbRecord dimension = Assert.Single(XlsbRecordReader.ReadAll(part), record => record.Type == 148);
            var cursor = new XlsbBinaryCursor(dimension.Data);
            return (cursor.ReadInt32(), cursor.ReadInt32(), cursor.ReadInt32(), cursor.ReadInt32());
        }

        private static IReadOnlyList<(int FirstColumn, int LastColumn)> ReadRowSpans(
            byte[] package,
            string partName,
            int row) {
            using var part = new MemoryStream(PackageEntries.ReadBytes(package, partName, ignoreCase: true), writable: false);
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(part).Where(record => record.Type == 0)) {
                var cursor = new XlsbBinaryCursor(record.Data);
                if (cursor.ReadInt32() != row - 1) continue;
                cursor.Skip(9);
                uint count = cursor.ReadUInt32();
                var spans = new List<(int FirstColumn, int LastColumn)>();
                for (uint index = 0; index < count; index++) {
                    spans.Add((cursor.ReadInt32(), cursor.ReadInt32()));
                }
                Assert.Equal(0, cursor.Remaining);
                return spans.AsReadOnly();
            }

            throw new Xunit.Sdk.XunitException($"Row {row} was not found in '{partName}'.");
        }

    }
}

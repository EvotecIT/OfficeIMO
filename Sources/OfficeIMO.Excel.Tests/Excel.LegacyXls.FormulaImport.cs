using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Write;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory] // PtgFuncVar (0x42) or PtgFunc (0x41) as the function table of [MS-XLS] 2.5.198.17 defines each function.
        [InlineData("ROW()", new byte[] { 0x42, 0, 0x08, 0 })]
        [InlineData("TRUNC(A1,1)", new byte[] { 0x44, 0, 0, 0, 0xc0, 0x1e, 1, 0, 0x42, 2, 0xc5, 0 })]
        [InlineData("FIXED(A1,1)", new byte[] { 0x44, 0, 0, 0, 0xc0, 0x1e, 1, 0, 0x42, 2, 0x0e, 0 })]
        [InlineData("SUMXMY2(A1,B1)", new byte[] { 0x64, 0, 0, 0, 0xc0, 0x64, 0, 0, 1, 0xc0, 0x41, 0x2f, 1 })]
        [InlineData("SUMX2MY2(A1,B1)", new byte[] { 0x64, 0, 0, 0, 0xc0, 0x64, 0, 0, 1, 0xc0, 0x41, 0x30, 1 })]
        [InlineData("SUMX2PY2(A1,B1)", new byte[] { 0x64, 0, 0, 0, 0xc0, 0x64, 0, 0, 1, 0xc0, 0x41, 0x31, 1 })]
        public void LegacyXls_FunctionsUseTheTokenExcelStoresThemWith(string formula, byte[] tokens) {
            byte[] bytes = LegacyXlsTestWorkbookBuilder.CreateFormulaImportWorkbook(false, Array.Empty<(ushort, byte[])>(),
                ("Data", new[] { LegacyXlsTestWorkbookBuilder.FormulaRecord(4, 3, 1.5d, tokens) }));

            Assert.Equal(formula, Assert.Single(LegacyXlsWorkbook.Load(bytes).Worksheets[0].Cells).FormulaText);
            Assert.True(LegacyXlsFormulaEncoder.TryEncode(formula, out byte[] written, out _));
            Assert.Equal(tokens, written);
        }

        [Fact]
        public void LegacyXls_SignsAndPercentInAnArgumentApplyToTheirOwnOperandOnly() {
            Assert.True(LegacyXlsFormulaEncoder.TryEncode("NOT(-A1+1<=100%)", out byte[] written, out _));

            Assert.Equal(new byte[] { 0x44, 0, 0, 0, 0xc0, 0x13, 0x1e, 1, 0, 0x03, 0x1e, 100, 0, 0x14, 0x0a, 0x41, 38, 0 }, written);
        }

        [Fact]
        public void LegacyXls_ReferencesToADeletedSheetKeepTheirFormulaInXlsxAndXls() {
            // #REF!A1+SUM(#REF!B1:B2), whose EXTERNSHEET entry has no sheet left (-1).
            byte[] tokens = { 0x5a, 0, 0, 0, 0, 0, 0xc0, 0x3b, 0, 0, 0, 0, 1, 0, 1, 0xc0, 1, 0xc0, 0x42, 1, 4, 0, 0x03 };
            byte[] bytes = LegacyXlsTestWorkbookBuilder.CreateFormulaImportWorkbook(false,
                new[] { LegacyXlsTestWorkbookBuilder.OwnSheets((-1, -1)), LegacyXlsTestWorkbookBuilder.NameRecord("Gone", 0) },
                ("Data", new[] { LegacyXlsTestWorkbookBuilder.FormulaErrorRecord(0, 0, 0x17, tokens) }));

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));
            using ExcelDocument xlsx = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
            byte[] xls = xlsx.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            Assert.Equal("#REF!A1+SUM(#REF!B1:B2)", ImportedFormula(xlsx.Sheets[0], 1, 1)!.Text);
            Assert.Equal("#REF!$A$1", xlsx.GetNamedRanges().Single(name => name.Name == "Gone").Reference);
            LegacyXlsWorkbook written = LegacyXlsWorkbook.Load(xls);
            Assert.Equal("#REF!+SUM(#REF!)", Assert.Single(written.Worksheets[0].Cells).FormulaText);
            Assert.Equal("#REF!", Assert.Single(written.DefinedNames).Reference);
        }

        [Fact]
        public void LegacyXls_DataTableKeepsItsInputCellsAndResultsInXlsxAndXls() {
            byte[] member = { 0x02, 2, 0, 2, 0 }; // PtgTbl to C3
            byte[] table = { 2, 0, 3, 0, 2, 3, 0x0c, 0, 0, 0, 1, 0, 0xff, 0xff, 1, 0 }; // C3:D4, row input B1, column input B65536
            byte[] bytes = LegacyXlsTestWorkbookBuilder.CreateFormulaImportWorkbook(false, Array.Empty<(ushort, byte[])>(),
                ("Data", new (ushort, byte[])[] {
                    LegacyXlsTestWorkbookBuilder.FormulaTextRecord(2, 2, member),
                    (0x0236, table),
                    (0x0207, new byte[] { 3, 0, 0, (byte)'l', (byte)'o', (byte)'w' }),
                    LegacyXlsTestWorkbookBuilder.FormulaRecord(2, 3, 11d, member),
                    LegacyXlsTestWorkbookBuilder.FormulaRecord(3, 2, 12d, member),
                    LegacyXlsTestWorkbookBuilder.FormulaRecord(3, 3, 13d, member)
                }));

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));
            using ExcelDocument xlsx = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
            using ExcelDocument xls = ExcelDocument.Load(new MemoryStream(xlsx.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

            foreach (ExcelSheet sheet in new[] { document.Sheets[0], xlsx.Sheets[0], xls.Sheets[0] }) {
                ExcelGridFormula formula = ImportedFormula(sheet, 3, 3)!;
                Assert.Equal(ExcelFormulaKind.DataTable, formula.FormulaType);
                Assert.Equal(("C3:D4", "B1", "B65536"), (formula.Reference, formula.R1, formula.R2));
                Assert.True(formula.DataTable2D);
                Assert.Equal("low", sheet.Cell(3, 3).GetValue<string>());
                Assert.Equal(13d, sheet.Cell(4, 4).GetValue<double>());
                Assert.Null(ImportedFormula(sheet, 4, 4));
            }
        }

        [Fact]
        public void LegacyXls_GroupDefinitionComesBeforeTheTextResultOfItsFirstCell() {
            using ExcelDocument created = ExcelDocument.Create();
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.Cell(1, 1).Value("low");
            sheet.SetArrayFormula("A1:A2", "CONCATENATE(\"lo\",\"w\")");
            sheet.Cell(2, 1).Value("low");
            byte[] written = created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            using ExcelDocument native = ExcelDocument.Load(new MemoryStream(written));
            ExcelGridCell first = native.Sheets[0].TryGetExistingCell(1, 1)!;
            first.ValueType = ExcelCellValueType.String;
            first.ValueText = "high";
            byte[] edited = native.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            Assert.Equal("high", LegacyXlsWorkbook.Load(edited).Worksheets[0].Cells[0].Value);
            foreach (byte[] bytes in new[] { written, edited }) {
                Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? file, out string? error), error);
                List<BiffRecord> records = BiffRecordReader.ReadRecords(file!.Streams["Workbook"], new()).ToList();
                int formula = records.FindIndex(record => record.Type == 0x0006);
                Assert.Equal(new ushort[] { 0x0006, 0x0221, 0x0207 }, records.Skip(formula).Take(3).Select(record => record.Type));
            }
        }

        [Theory]
        [InlineData("LOOKUP(1,A1:A3,B1:B3,C1)")]
        [InlineData("MATCH(1,A1:A3,0,C1)")]
        [InlineData("TREND(A1:A3,B1:B3,B4,TRUE,C1)")]
        [InlineData("GROWTH(A1:A3,B1:B3,B4,TRUE,C1)")]
        public void LegacyXls_CallWithMoreArgumentsThanTheFunctionHasIsNotWritten(string formula) =>
            Assert.False(LegacyXlsFormulaEncoder.TryEncode(formula, out _, out _));

        [Fact]
        public void LegacyXls_SheetNameKeepsTheOuterSpacesItsReferencesUse() {
            byte[] bytes = LegacyXlsTestWorkbookBuilder.CreateFormulaImportWorkbook(false,
                new[] { LegacyXlsTestWorkbookBuilder.OwnSheets((1, 1)), LegacyXlsTestWorkbookBuilder.NameRecord("Rate", 0) },
                ("Data", new[] { LegacyXlsTestWorkbookBuilder.FormulaRecord(0, 0, 5d, new byte[] { 0x1e, 5, 0 }) }),
                ("Data ", new[] { LegacyXlsTestWorkbookBuilder.FormulaRecord(0, 0, 7d, new byte[] { 0x1e, 7, 0 }) }),
                ("Sum", new[] { LegacyXlsTestWorkbookBuilder.FormulaRecord(0, 0, 0d, new byte[] { 0x5a, 0, 0, 0, 0, 0, 0xc0 }) }));

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));
            using ExcelDocument xlsb = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
            using ExcelDocument xls = ExcelDocument.Load(new MemoryStream(xlsb.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

            foreach (ExcelDocument workbook in new[] { document, xlsb, xls }) {
                workbook.Sheets[2].Calculate();
                Assert.Equal(new[] { "Data", "Data ", "Sum" }, workbook.Sheets.Select(sheet => sheet.Name));
                Assert.Equal(7d, workbook.Sheets[2].Cell(1, 1).GetValue<double>());
                Assert.Equal("'Data '!$A$1", workbook.GetNamedRanges().Single(name => name.Name == "Rate").Reference);
            }
        }

        [Fact]
        public void LegacyXls_Biff5FormulasAreImported() {
            byte[] ownSheet = { 0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 };
            byte[] name = new byte[] { 0, 0, 0, 4, 18, 0, 0, 0, 0, 0, 0, 0, 0, 0, (byte)'R', (byte)'a', (byte)'t', (byte)'e', 0x3a }
                .Concat(ownSheet).Concat(new byte[] { 0, 0, 1 }).ToArray(); // Rate = Data!$B$1
            byte[] product = new byte[] { 0x5a }.Concat(ownSheet).Concat(new byte[] { 0, 0xc0, 0 }) // Data!A1
                .Concat(new byte[] { 0x43, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0x05 }).ToArray(); // *Rate
            byte[] shared = { 0x4c, 0, 0xc0, 0xff, 0x1e, 2, 0, 0x05 }; // the cell to the left times 2
            byte[] bytes = LegacyXlsTestWorkbookBuilder.CreateFormulaImportWorkbook(true, new[] { ((ushort)0x0018, name) },
                ("Data", Array.Empty<(ushort, byte[])>()),
                ("Sum", new (ushort, byte[])[] {
                    LegacyXlsTestWorkbookBuilder.FormulaRecord(0, 0, 3d, product),
                    LegacyXlsTestWorkbookBuilder.FormulaRecord(0, 1, 6d, new byte[] { 0x01, 0, 0, 1, 0 }),
                    LegacyXlsTestWorkbookBuilder.SharedFormulaRecord(0, 1, 1, 1, shared),
                    LegacyXlsTestWorkbookBuilder.FormulaTextRecord(1, 0, new byte[] { 0x44, 0, 0xc0, 0, 0x17, 1, 0xe9, 0x08 }), // A1&"é"
                    (0x0207, new byte[] { 2, 0, (byte)'3', 0xe9 }),
                    LegacyXlsTestWorkbookBuilder.FormulaRecord(1, 1, 0d, new byte[] { 0x01, 0, 0, 1, 0 })
                }));

            LegacyXlsWorkbook workbook = LegacyXlsWorkbook.Load(bytes);

            Assert.Equal(new[] { "'Data'!A1*Rate", "A1*2", "A1&\"é\"", "A2*2" }, workbook.Worksheets[1].Cells.Select(cell => cell.FormulaText));
            Assert.Equal("3é", workbook.Worksheets[1].Cells[2].Value);
            Assert.Equal("'Data'!$B$1", Assert.Single(workbook.DefinedNames).Reference);
        }

        [Fact]
        public void LegacyXls_ColumnPageBreakOutsideTheSheetIsReportedAndTheOthersKept() {
            byte[] bytes = LegacyXlsTestWorkbookBuilder.CreateFormulaImportWorkbook(false, Array.Empty<(ushort, byte[])>(),
                ("Data", new[] { ((ushort)0x001a, new byte[] { 2, 0, 2, 0, 0, 0, 72, 0, 0xff, 0xff, 0, 0, 72, 0 }) }));

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));

            Assert.Equal(new[] { 2 }, document.Sheets[0].GetManualColumnPageBreaks());
            Assert.Contains(document.LegacyXlsImportDiagnostics, diagnostic => diagnostic.Code == "xls-biff-sheet-record-invalid" && diagnostic.RecordType == 0x001a);
        }

        private static ExcelGridFormula? ImportedFormula(ExcelSheet sheet, int row, int column) =>
            sheet.TryGetExistingCell(row, column)!.CellFormula;

        private static partial class LegacyXlsTestWorkbookBuilder {
            /// <summary>Builds a BIFF8 or BIFF5 workbook file from the records of its globals and worksheets.</summary>
            internal static byte[] CreateFormulaImportWorkbook(bool biff5, (ushort Type, byte[] Payload)[] globals, params (string Name, (ushort Type, byte[] Payload)[] Records)[] sheets) {
                byte[] Bof(byte kind) => biff5 ? new byte[] { 0x00, 0x05, kind, 0x00 } : new byte[] { 0x00, 0x06, kind, 0x00, 0xdb, 0x0b, 0xcc, 0x07 };
                using var stream = new MemoryStream();
                var positions = new List<int>();
                WriteRecord(stream, 0x0809, Bof(0x05));
                foreach ((string name, _) in sheets) {
                    positions.Add((int)stream.Position + 4);
                    WriteRecord(stream, 0x0085, biff5 ? BuildBiff5BoundSheetPayload(0, name) : BuildBoundSheetPayload(0, name));
                }

                foreach ((ushort type, byte[] payload) in globals) WriteRecord(stream, type, payload);
                WriteRecord(stream, 0x000a, Array.Empty<byte>());
                var offsets = new List<int>();
                foreach ((_, (ushort, byte[])[] records) in sheets) {
                    offsets.Add((int)stream.Position);
                    WriteRecord(stream, 0x0809, Bof(0x10));
                    foreach ((ushort type, byte[] payload) in records) WriteRecord(stream, type, payload);
                    WriteRecord(stream, 0x000a, Array.Empty<byte>());
                }

                byte[] bytes = stream.ToArray();
                for (int index = 0; index < offsets.Count; index++) BitConverter.GetBytes(offsets[index]).CopyTo(bytes, positions[index]);
                return LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(bytes);
            }

            internal static (ushort, byte[]) FormulaRecord(ushort row, ushort column, double value, byte[] tokens) =>
                (0x0006, BuildFormulaNumberPayload(row, column, value, formulaTokens: tokens));

            internal static (ushort, byte[]) FormulaErrorRecord(ushort row, ushort column, byte error, byte[] tokens) =>
                (0x0006, BuildFormulaErrorResultPayload(row, column, error, tokens));

            internal static (ushort, byte[]) FormulaTextRecord(ushort row, ushort column, byte[] tokens) =>
                (0x0006, BuildFormulaStringResultPayload(row, column, tokens));

            internal static (ushort, byte[]) SharedFormulaRecord(ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn, byte[] tokens) =>
                (0x04bc, BuildSharedFormulaPayload(firstRow, firstColumn, lastRow, lastColumn, tokens));

            /// <summary>A name for cell $A$1 of an EXTERNSHEET entry.</summary>
            internal static (ushort, byte[]) NameRecord(string name, byte externSheet) =>
                (0x0018, new byte[] { 0, 0, 0, (byte)name.Length, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 }
                    .Concat(Encoding.ASCII.GetBytes(name)).Concat(new byte[] { 0x3a, externSheet, 0, 0, 0, 0, 0 }).ToArray());

            internal static (ushort, byte[]) OwnSheets(params (short First, short Last)[] sheets) =>
                (0x0017, BuildExternSheetPayload(sheets.Select(sheet => ((ushort)0, sheet.First, sheet.Last)).ToArray()));
        }
    }
}

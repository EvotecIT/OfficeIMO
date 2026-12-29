using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;
using DocumentFormat.OpenXml.Spreadsheet;
using Rich = DocumentFormat.OpenXml.Office2019.Excel.RichData;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("Blocked", "G1", "#SPILL!")]
        [InlineData("Merged", "G1", "#SPILL!")]
        [InlineData("Table", "G1", "#SPILL!")]
        [InlineData("Edge", "XFD1048576", "#SPILL!")]
        [InlineData("EmptyFilter", "G1", "#CALC!")]
        [InlineData("EmptyUnique", "G1", "#CALC!")]
        [InlineData("ZeroRows", "G1", "#CALC!")]
        [InlineData("ZeroColumns", "G1", "#CALC!")]
        [InlineData("NegativeRows", "G1", "#VALUE!")]
        [InlineData("NegativeColumns", "G1", "#VALUE!")]
        [InlineData("EmptyUnique", "I1", "#CALC!")]
        [InlineData("Blocked", "I1", "#SPILL!")]
        public void RichValueErrors_NativeCachesAgreeAcrossObjectModelAndReaders(string sheetName, string anchor, string expected) {
            string path = Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx");
            var (row, column) = ExcelA1.ParseCellRef(anchor);
            using (var document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document[sheetName];
                Assert.Equal(expected, sheet.Cell(row, column).GetValue().Value);
                Assert.True(sheet.TryGetCellText(row, column, out string text));
                Assert.Equal(expected, text);
                Assert.True(sheet.TryGetCachedFormulaValue(row, column, out string? cached));
                Assert.Equal(expected, cached);
                using var dataReader = document.CreateDataReader(new ExcelReaderOptions { SheetName = sheetName, A1Range = anchor + ":" + anchor, HasHeaderRow = false });
                Assert.True(dataReader.Read());
                Assert.Equal(expected, dataReader.GetValue(0));
            }
            using (var document = ExcelDocument.Load(path)) {
                var sheet = document[sheetName];
                Assert.Equal(expected, sheet.EnumerateCells().Single(cell => cell.Row == row && cell.Column == column).Value);
                Assert.Equal(expected, sheet.EnumerateCells().Single(cell => cell.Row == row && cell.Column == column).Value);
            }
            using (var reader = ExcelDocumentReader.Open(path)) {
                Assert.Equal(expected, reader.GetSheet(sheetName).ReadRange(anchor + ":" + anchor)[0, 0]);
            }
            var options = new ExcelReaderOptions { SheetName = sheetName, A1Range = anchor + ":" + anchor, HasHeaderRow = false };
            using (var reader = ExcelDocument.OpenReader(path, options)) {
                Assert.True(reader.Read());
                Assert.Equal(expected, reader.GetValue(0));
            }
            using (var reader = ExcelDocument.OpenReader(File.ReadAllBytes(path), options)) {
                Assert.True(reader.Read());
                Assert.Equal(expected, reader.GetValue(0));
            }
        }

        [Fact]
        public void RichValueErrors_SurviveXlsbAndAnEditOfTheLoadedFile() {
            // Saved by Excel, with blocked spills, empty arrays and formulas that pass both errors on.
            using var source = ExcelDocument.Load(Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx"));
            List<string> expected = ShownErrors(source);
            Assert.Contains("Blocked!G1=#SPILL!", expected);
            Assert.Contains("EmptyFilter!G1=#CALC!", expected);
            var xlsb = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };

            byte[] saved = source.ToBytes(xlsb);
            using var loaded = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(expected, ShownErrors(loaded));
            Assert.Equal(saved, loaded.ToBytes(xlsb));
            using var asXlsx = ExcelDocument.Load(new MemoryStream(loaded.ToBytes()));
            Assert.Equal(expected, ShownErrors(asXlsx));
            Assert.Empty(asXlsx.ValidateDocument());

            // The error moves with its cell, and the other worksheets keep theirs.
            ExcelSheet sheet = loaded["EmptyFilter"];
            sheet.InsertRows(1);
            using var edited = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(xlsb)));
            Assert.Equal("#CALC!", edited["EmptyFilter"].Cell(2, 7).GetValue().Value);
            Assert.Equal(expected.Where(cell => !cell.StartsWith("EmptyFilter!", StringComparison.Ordinal)),
                ShownErrors(edited).Where(cell => !cell.StartsWith("EmptyFilter!", StringComparison.Ordinal)));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RichValueErrors_CanBeAddedToALoadedXlsb(bool hasMetadata) {
            var xlsb = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
            using var created = ExcelDocument.Create();
            ExcelSheet data = created.AddSheet("Data");
            data.Cell(1, 1).Value(1d);
            if (hasMetadata) data.SetDynamicArrayFormula("C1", "SEQUENCE(2)");
            created.Calculate();
            using var loaded = ExcelDocument.Load(new MemoryStream(created.ToBytes(xlsb)));

            loaded["Data"].SetArrayFormula("G1:G1", "SEQUENCE(0)");
            loaded["Data"].CellFormula(1, 9, "G1");
            loaded.Calculate();

            using var reloaded = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(xlsb)));
            Assert.Equal(new[] { "Data!G1=#CALC!", "Data!I1=#CALC!" }, ShownErrors(reloaded));
            Assert.Equal(hasMetadata ? 1 : 0, reloaded["Data"].InspectFormulas().Formulas.Count(formula => formula.IsDynamicArray));
        }

        [Fact]
        public void RichValueErrors_BecomeTheStoredErrorInXlsAndAreReported() {
            using var source = ExcelDocument.Create();
            source.AddSheet("Data").SetArrayFormula("G1:G1", "SEQUENCE(0)");
            source.Calculate();
            var refused = Assert.Throws<OfficeConversionException>(() => source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
            Assert.Contains("no #CALC! error", refused.Message, StringComparison.Ordinal);

            using var xls = ExcelDocument.Load(new MemoryStream(source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report })));
            Assert.Equal("#VALUE!", xls["Data"].Cell(1, 7).GetValue().Value);
        }

        [Theory]
        [InlineData("unknown kind", "details of newer errors")]
        [InlineData("unresolved block", "rich data features")]
        [InlineData("oversized part", "rich data features")]
        public void RichValueErrors_ThatXlsCannotNameAreReported(string change, string reported) {
            byte[] xlsx = change switch {
                "unknown kind" => EditPart(CreateEmptyArrayError().ToBytes(), "rdrichvalue.xml", xml => ReplaceOnce(xml, "v>13<", "v>99<")),
                "unresolved block" => EditPart(CreateEmptyArrayError().ToBytes(), "metadata1.xml", xml => ReplaceOnce(xml, " v=\"0\"/></x:bk></x:valueMetadata>", "/></x:bk></x:valueMetadata>")),
                _ => EditPart(CreateEmptyArrayError().ToBytes(), "rdrichvalue.xml", xml => xml.Insert(xml.LastIndexOf("</", StringComparison.Ordinal), new string(' ', 17 * 1024 * 1024)))
            };
            using var loaded = ExcelDocument.Load(new MemoryStream(xlsx));

            var refused = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

            Assert.Contains(reported, refused.Message, StringComparison.Ordinal);
            using var xls = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report })));
            Assert.Equal("#VALUE!", xls["Data"].Cell(1, 7).GetValue().Value);
        }

        [Theory]
        [InlineData("empty metadata")]
        [InlineData("truncated header")]
        [InlineData("truncated block")]
        [InlineData("wrong count")]
        [InlineData("broken values")]
        [InlineData("no values")]
        [InlineData("missing field")]
        [InlineData("repeated types")]
        [InlineData("cut-off cell record")]
        [InlineData("cell names a missing block")]
        public void RichValueErrors_ADamagedXlsbOpensAndDoesNotTakeNewErrors(string damage) {
            byte[] xlsb = CreateEmptyArrayError().ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
            xlsb = damage switch {
                "empty metadata" => EditPart(xlsb, "metadata.bin", static _ => Array.Empty<byte>()),
                "truncated header" => EditRecord(xlsb, "metadata.bin", 335, static data => data.Take(6).ToArray()),
                "truncated block" => EditRecord(xlsb, "metadata.bin", 51, static data => data.Take(4).ToArray()),
                "wrong count" => EditRecord(xlsb, "metadata.bin", 339, static data => new byte[4].Concat(data.Skip(4)).ToArray()),
                "broken values" => EditPart(xlsb, "rdrichvalue.xml", static _ => System.Text.Encoding.UTF8.GetBytes("<broken")),
                "no values" => EditPart(xlsb, "rdrichvalue.xml", static _ => System.Text.Encoding.UTF8.GetBytes("<rvData xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\" count=\"0\"/>")),
                "missing field" => EditPart(xlsb, "rdrichvalue.xml", static (string xml) => System.Text.RegularExpressions.Regex.Replace(xml, @"<(\w+:)?v>13</(\w+:)?v>", string.Empty)),
                "repeated types" => EditPart(xlsb, "metadata.bin", static (byte[] content) => {
                    var records = OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordReader.ReadAll(new MemoryStream(content)).ToList();
                    int types = records.FindIndex(static record => record.Type == 334), end = records.FindIndex(static record => record.Type == 336);
                    records.InsertRange(end + 1, records.GetRange(types, end - types + 1));
                    using var output = new MemoryStream();
                    foreach (var record in records) OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordWriter.Write(output, record.Type, record.Data);
                    return output.ToArray();
                }),
                "cut-off cell record" => EditRecord(xlsb, "sheet1.bin", 50, static _ => new byte[] { 1, 0 }),
                _ => EditRecord(xlsb, "sheet1.bin", 50, static _ => new byte[] { 2, 0, 0, 0 })
            };
            using var loaded = ExcelDocument.Load(new MemoryStream(xlsb));
            Assert.Equal("#VALUE!", loaded["Data"].Cell(1, 7).GetValue().Value);

            // Another error than the stored one, which needs a new block.
            loaded["Data"].Cell(2, 9).SetValue("x");
            loaded["Data"].SetDynamicArrayFormula("I1", "SEQUENCE(3)");
            loaded.Calculate();
            Assert.Equal("#SPILL!", loaded["Data"].Cell(1, 9).GetValue().Value);

            var refused = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            Assert.Contains("rich values", refused.Message, StringComparison.Ordinal);
            using var saved = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report })));
            Assert.Equal("#VALUE!", saved["Data"].Cell(1, 9).GetValue().Value);
        }

        [Fact]
        public void RichValueErrors_CalculationReusesEqualErrorsAndReadsNewOnesAtOnce() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int column = 1; column <= 6; column++) {
                // The number of rows is part of the error, so the last three columns repeat the first three.
                sheet.SetDynamicArrayFormula(ExcelA1.CellReference(1, column), $"SEQUENCE({(column - 1) % 3 + 2})");
                sheet.Cell(2, column).SetValue("x");
            }
            document.Calculate();
            string?[] Shown(ExcelSheet shown) => Enumerable.Range(1, 7).Select(column => shown.Cell(1, column).GetValue().Value as string).ToArray();
            var spills = Enumerable.Repeat("#SPILL!", 6);
            Assert.Equal(spills.Append(null), Shown(sheet));

            sheet.SetArrayFormula("G1:G1", "SEQUENCE(0)");
            document.Calculate();
            Assert.Equal(spills.Append("#CALC!"), Shown(sheet));

            using var loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(spills.Append("#CALC!"), Shown(loaded["Data"]));
            loaded.Calculate();
            var values = ExcelPartRef.Workbook(loaded).FirstPartOfKind(ExcelPartKind.RichValues).Root;
            Assert.Equal(4, values.Children().Count);
            Assert.Equal(4U, values.UInt32Attribute("count"));
        }

        [Fact]
        public void RichValueErrors_ManyValuesOfALongStructureShareItsText() {
            const string ns = "xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\"";
            const int count = 20_000;
            static OfficeIMO.OpenXml.Internal.OfficeXmlNode Parse(string xml) => OfficeIMO.Excel.Xlsb.XlsbWorkbookReader.ParseRichData(System.Text.Encoding.UTF8.GetBytes(xml));
            // The names alone would take 8 GB if each value held a copy.
            string keys = "<k n=\"errorType\" t=\"i\"/><k n=\"" + new string('n', 200_000) + "\" t=\"i\"/>";
            var structures = Parse($"<rvStructures {ns}><s t=\"_error\">{keys}</s><s t=\"_error\">{keys}</s><s t=\"_error\"><k n=\"errorType\" t=\"i\"/><k n=\"n\" t=\"i\"/></s></rvStructures>");
            var values = Parse($"<rvData {ns}>" + string.Concat(Enumerable.Range(0, count).Select(index => $"<rv s=\"0\"><v>8</v><v>{index}</v></rv>"))
                + "<rv s=\"1\"><v>8</v><v>5</v></rv><rv s=\"2\"><v>8</v><v>5</v></rv></rvData>");

            Func<uint, RichValueError?> decode = RichValueErrorLookup.CreateDecoder(values, structures);
            string[] identities = Enumerable.Range(0, count + 2).Select(index => decode((uint)index)!.Key).ToArray();

            Assert.Equal(count + 1, identities.Distinct().Count());
            Assert.Equal(identities[5], identities[count]);
        }

        private static ExcelDocument CreateEmptyArrayError() {
            ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").SetArrayFormula("G1:G1", "SEQUENCE(0)");
            document.Calculate();
            return document;
        }

        private static string ReplaceOnce(string xml, string text, string replacement) {
            Assert.Contains(text, xml, StringComparison.Ordinal);
            return xml.Replace(text, replacement);
        }

        private static byte[] EditPart(byte[] file, string name, Func<string, string> edit) =>
            EditPart(file, name, content => System.Text.Encoding.UTF8.GetBytes(edit(System.Text.Encoding.UTF8.GetString(content))));

        private static byte[] EditRecord(byte[] file, string name, int type, Func<byte[], byte[]> edit) => EditPart(file, name, content => {
            var records = OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordReader.ReadAll(new MemoryStream(content));
            Assert.Contains(records, record => record.Type == type);
            using var output = new MemoryStream();
            foreach (var record in records) OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordWriter.Write(output, record.Type, record.Type == type ? edit(record.Data) : record.Data);
            return output.ToArray();
        });

        private static byte[] EditPart(byte[] file, string name, Func<byte[], byte[]> edit) {
            using var package = new MemoryStream();
            package.Write(file, 0, file.Length);
            using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
                var entry = Assert.Single(archive.Entries, item => item.Name == name);
                using var content = new MemoryStream();
                using (Stream input = entry.Open()) input.CopyTo(content);
                using Stream output = entry.Open();
                output.SetLength(0);
                byte[] changed = edit(content.ToArray());
                output.Write(changed, 0, changed.Length);
            }
            return package.ToArray();
        }

        private static List<string> ShownErrors(ExcelDocument document) => document.Sheets
            .SelectMany(sheet => sheet.EnumerateCells().Where(cell => cell.Value is "#SPILL!" or "#CALC!")
                .Select(cell => sheet.Name + "!" + ExcelA1.CellReference(cell.Row, cell.Column) + "=" + cell.Value)).ToList();

        [Theory]
        [InlineData("SEQUENCE(0)", false)]
        [InlineData("SEQUENCE(0)", true)]
        [InlineData("SEQUENCE(1,0)", false)]
        [InlineData("SEQUENCE(1,0)", true)]
        [InlineData("FILTER(A1:A2,B1:B2)", false)]
        [InlineData("FILTER(A1:A2,B1:B2)", true)]
        [InlineData("UNIQUE(A1:A2,FALSE,TRUE)", false)]
        [InlineData("UNIQUE(A1:A2,FALSE,TRUE)", true)]
        public void RichValueErrors_EmptyArraysSaveReopenAndPreserveImages(string formula, bool includeImage) {
            string path = Path.Combine(_directoryWithFiles, "ModernErrors.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(1d); sheet.Cell(2, 1).Value(1d);
                sheet.Cell(1, 2).Value(0d); sheet.Cell(2, 2).Value(0d);
                if (includeImage) sheet.SetInCellImage(1, 4, TinyPng, altText: "Retained image");
                sheet.SetArrayFormula("G1:G1", formula);
                sheet.Cell(1, 9).Formula("G1");
                sheet.Cell(1, 10).Formula("IFERROR(G1,\"empty\")");
                Assert.Equal(3, document.Calculate());
                Assert.Equal("#CALC!", sheet.Cell(1, 7).GetValue().Value);
                Assert.Equal("#CALC!", sheet.Cell(1, 9).GetValue().Value);
                Assert.Equal("empty", sheet.Cell(1, 10).GetValue().Value);
                int valueCount = document.SdkWorkbookPart().RdRichValueParts.Single().RichValueData!.ChildElements.Count;
                Assert.Equal(3, document.Calculate());
                Assert.Equal(valueCount, document.SdkWorkbookPart().RdRichValueParts.Single().RichValueData!.ChildElements.Count);
                if (includeImage) Assert.Equal(TinyPng, Assert.Single(sheet.GetInCellImages()).Bytes);
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
            }
            using (var document = ExcelDocument.Load(path)) {
                Assert.Equal("#CALC!", document["Data"].Cell(1, 7).GetValue().Value);
                if (includeImage) Assert.Equal(TinyPng, Assert.Single(document["Data"].GetInCellImages()).Bytes);
                Assert.Empty(document.ValidateDocument());
            }
            AssertWorkbookOpensViaExcelComWhenAvailable(path, "Modern cached errors and retained images must open and calculate in desktop Excel.",
                new Dictionary<string, string> { ["G1"] = "#CALC!", ["I1"] = "#CALC!", ["J1"] = "empty" });
        }

        [Theory]
        [InlineData("SORT(UNIQUE(A1:A2))", "_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A2))")]
        [InlineData("FILTER(A1:A2,B1:B2,\"SEQUENCE(0)\")", "_xlfn._xlws.FILTER(A1:A2,B1:B2,\"SEQUENCE(0)\")")]
        [InlineData("_xlfn.SEQUENCE(0)", "_xlfn.SEQUENCE(0)")]
        [InlineData("SUM('SEQUENCE(0)'!A1)", "SUM('SEQUENCE(0)'!A1)")]
        [InlineData("SUM(Table1[SEQUENCE(0)])", "SUM(Table1[SEQUENCE(0)])")]
        public void ArrayFormulaAuthoring_QualifiesFunctionsAndPreservesReferenceText(string formula, string expected) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.SetArrayFormula("G1:G1", formula);
            Assert.Equal(expected, sheet.GetFormulaText(1, 7));
        }

        [Theory]
        [InlineData("sheet")]
        [InlineData("document")]
        [InlineData("save")]
        [InlineData("array")]
        public void RichValueErrors_CacheClearingDoesNotResurrectErrors(string mode) {
            string path = Path.Combine(_directoryWithFiles, "ClearedErrors.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.SetInCellImage(1, 4, TinyPng, altText: "Retained image");
                sheet.SetArrayFormula("G1:G1", "SEQUENCE(0)");
                Assert.Equal(1, document.Calculate());
                Assert.Equal("#CALC!", sheet.Cell(1, 7).GetValue().Value);
                if (mode == "sheet") sheet.ClearCachedFormulaResults();
                else if (mode == "document") document.ClearCachedFormulaResults();
                else if (mode == "array") sheet.ClearArrayFormula("G1");
                document.Save(new ExcelSaveOptions { ClearCachedFormulaResultsBeforeSave = mode == "save" });
                sheet = document["Data"];
                Assert.False(sheet.TryGetCachedFormulaValue(1, 7, out _));
                Assert.Null(sheet.Cell(1, 7).GetValue().Value);
                Assert.Null(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "G1").ValueMetadataIndex);
                Assert.Equal(TinyPng, Assert.Single(sheet.GetInCellImages()).Bytes);
            }
            using (var document = ExcelDocument.Load(path)) {
                Assert.False(document["Data"].TryGetCachedFormulaValue(1, 7, out _));
                Assert.Equal(TinyPng, Assert.Single(document["Data"].GetInCellImages()).Bytes);
            }
            using var reader = ExcelDocumentReader.Open(path);
            Assert.Equal(mode == "array" ? null : "_xlfn.SEQUENCE(0)", reader.GetSheet("Data").ReadRange("G1:G1")[0, 0]);
        }

        [Fact]
        public void RichValueErrors_MissingSerializedPayloadDoesNotCreateACache() {
            string path = Path.Combine(_directoryWithFiles, "MissingPayload.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Data");
                sheet.SetArrayFormula("G1:G1", "SEQUENCE(0)");
                Assert.Equal(1, document.Calculate());
                ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single().ValueText = null;
                Assert.False(sheet.TryGetCachedFormulaValue(1, 7, out _));
                document.Save();
            }
            using var reader = ExcelDocument.OpenReader(path,
                new ExcelReaderOptions { SheetName = "Data", A1Range = "G1:G1", HasHeaderRow = false });
            Assert.True(reader.Read());
            Assert.Equal("_xlfn.SEQUENCE(0)", reader.GetValue(0));
        }

        [Fact]
        public void RichValueErrors_DependencyGuardKeepsRichCache() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.SetArrayFormula("G1:G1", "SEQUENCE(0)");
            Assert.Equal(1, document.Calculate());
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single();
            cell.CellFormula = new ExcelGridFormula("G1");
            Assert.Equal(0, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out string? cached));
            Assert.Equal("#CALC!", cached);
            Assert.NotNull(cell.ValueMetadataIndex);
            Assert.True(cell.CellFormula.CalculateCell!.Value);
        }

        [Theory]
        [InlineData("xl/metadata.xml")]
        [InlineData("xl/richData/rdrichvalue.xml")]
        [InlineData("xl/richData/rdrichvaluestructure.xml")]
        public void RichValueErrors_OversizedPartsAreRejectedBeforeDomMaterialization(string entryName) {
            string path = Path.Combine(_directoryWithFiles, "OversizedErrors.xlsx");
            File.Copy(Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx"), path);
            using (var archive = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Update)) {
                var entry = archive.GetEntry(entryName)!;
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry(entryName).Open());
                int rootStart = xml.IndexOf('>', xml.IndexOf("?>", StringComparison.Ordinal) + 2) + 1;
                writer.Write(xml.Substring(0, rootStart));
                string padding = new string(' ', 1024);
                for (int index = 0; index < 16 * 1024 + 1; index++) writer.Write(padding);
                writer.Write(xml.Substring(rootStart));
            }
            using var document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            OfficeIMO.Excel.OpenXml.ExcelPartRef workbook = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document);
            var parts = new[] {
                workbook.FirstPartOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.CellMetadata),
                Assert.Single(workbook.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.RichValues)),
                Assert.Single(workbook.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.RichValueStructures))
            };
            Assert.All(parts, part => Assert.True(part.Exists));
            Assert.All(parts, part => Assert.False(part.IsRootLoaded));
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document["EmptyUnique"].Cell(1, 7).GetValue());
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document["EmptyUnique"].EnumerateCells().ToArray());
            using var standalone = ExcelDocumentReader.Open(path);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => standalone.GetSheet("EmptyUnique").EnumerateCells().ToArray());
            Assert.All(parts, part => Assert.False(part.IsRootLoaded));
        }

        [Fact]
        public void RichValueErrors_EditableRootsDoNotKeepStaleErrorMappings() {
            string path = Path.Combine(_directoryWithFiles, "Editable.xlsx");
            File.Copy(Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx"), path);
            using var document = ExcelDocument.Load(path);
            var sheet = document["EmptyUnique"];
            Assert.Equal("#CALC!", sheet.Cell(1, 7).GetValue().Value);
            SdkMarkupEdits.Edit<DocumentFormat.OpenXml.Packaging.RdRichValuePart>(document,
                SdkMarkupEdits.WorkbookPart(document, OfficeIMO.Excel.OpenXml.ExcelPartKind.RichValues),
                part => part.RichValueData!.Elements<Rich.RichValue>().First().Elements<Rich.Value>().First().Text = "8");
            Assert.Equal("#SPILL!", sheet.Cell(1, 7).GetValue().Value);
        }

        [Fact]
        public void RichValueErrors_ReplacedPartsAreCheckedBeforeTheirContentIsLoaded() {
            using var document = ExcelDocument.Load(new MemoryStream(File.ReadAllBytes(Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx"))));
            var sheet = document["EmptyUnique"];
            Assert.Equal("#CALC!", sheet.Cell(1, 7).GetValue().Value);
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            ExcelPartRef metadata = workbook.FirstPartOfKind(ExcelPartKind.CellMetadata);

            metadata.Feed(new byte[16 * 1024 * 1024 + 1]);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => sheet.Cell(1, 7).GetValue());
            Assert.False(metadata.IsRootLoaded);

            // Without the errors themselves, the damaged list of their names doesn't matter.
            metadata.FeedMetadata("<damaged");
            workbook.DeletePart(workbook.FirstPartOfKind(ExcelPartKind.RichValues));
            Assert.Equal("#VALUE!", sheet.Cell(1, 7).GetValue().Value);
        }

        [Fact]
        public void RichValueErrors_UnresolvableMetadataRetainsOrdinaryFallback() {
            string path = Path.Combine(_directoryWithFiles, "InvalidMetadata.xlsx");
            File.Copy(Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "dynamic-spills.xlsx"), path);
            using var document = ExcelDocument.Load(path);
            var sheet = document["EmptyUnique"];
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(item => item.Reference == "G1");
            cell.ValueMetadataIndex = uint.MaxValue;
            Assert.Equal("#VALUE!", sheet.Cell(1, 7).GetValue().Value);
            cell.ValueMetadataIndex = 1;
            OfficeIMO.Excel.OpenXml.ExcelPartRef metadataPart = SdkMarkupEdits.WorkbookPart(document, OfficeIMO.Excel.OpenXml.ExcelPartKind.CellMetadata);
            SdkMarkupEdits.Edit<DocumentFormat.OpenXml.Packaging.CellMetadataPart>(document, metadataPart, part =>
                part.Metadata!.GetFirstChild<ValueMetadata>()!.Elements<MetadataBlock>().First().Elements<MetadataRecord>().First().RemoveAttribute("v", ""));
            Assert.Equal("#VALUE!", sheet.Cell(1, 7).GetValue().Value);
            SdkMarkupEdits.Edit<DocumentFormat.OpenXml.Packaging.CellMetadataPart>(document, metadataPart, part =>
                part.Metadata!.GetFirstChild<ValueMetadata>()!.Elements<MetadataBlock>().First().Elements<MetadataRecord>().First().Val = 0);
            SdkMarkupEdits.Edit<DocumentFormat.OpenXml.Packaging.RdRichValueStructurePart>(document,
                SdkMarkupEdits.WorkbookPart(document, OfficeIMO.Excel.OpenXml.ExcelPartKind.RichValueStructures), part =>
                    part.RichValueStructures!.Elements<Rich.RichValueStructure>().First()
                        .Elements<Rich.Key>().Single(key => key.N?.Value == "errorType").RemoveAttribute("t", ""));
            Assert.Equal("#VALUE!", sheet.Cell(1, 7).GetValue().Value);
        }
    }
}

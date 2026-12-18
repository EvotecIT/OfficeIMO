using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Save_HonoursFileConflictAndMaxOutputBytes() {
            string directory = Path.Combine(_directoryWithFiles, "SaveOutputPolicy-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            string existing = Path.Combine(directory, "existing.xlsx");
            try {
                File.WriteAllText(existing, "Another creator's file");
                using var document = ExcelDocument.Create();
                document.AddSheet("Data").Cell(1, 1).Value("Kept out");

                var refuse = new ExcelSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail };
                Assert.ThrowsAny<IOException>(() => document.SaveCopy(existing, refuse));
                Assert.Equal("Another creator's file", File.ReadAllText(existing));

                using var tooSmall = new MemoryStream();
                Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(tooSmall, new ExcelSaveOptions { MaxOutputBytes = 64 })).LimitName);
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }

        [Fact]
        public void PathSave_KeepsTheConflictPolicyItStartedWith() {
            string path = Path.Combine(_directoryWithFiles, "SnapshotPolicy-" + Guid.NewGuid().ToString("N") + ".xlsx");
            var options = new ExcelSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail, FastPackageWriter = false };
            using var document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("Kept out");
            document.Execution.OnTiming = (_, _) => {
                options.FileConflict = OfficeFileConflictPolicy.Replace;
                File.WriteAllText(path, "Another creator's file");
            };

            Assert.ThrowsAny<IOException>(() => document.Save(path, options));
            Assert.Equal(OfficeFileConflictPolicy.Replace, options.FileConflict);
            Assert.Equal("Another creator's file", File.ReadAllText(path));
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xlsb, true, false)]
        [InlineData(ExcelFileFormat.Xlsb, true, true)]
        [InlineData(ExcelFileFormat.Xlsb, false, false)]
        [InlineData(ExcelFileFormat.Xlsb, false, true)]
        [InlineData(ExcelFileFormat.Xls, false, false)]
        [InlineData(ExcelFileFormat.Xls, false, true)]
        [InlineData(ExcelFileFormat.Xlsx, false, false)]
        [InlineData(ExcelFileFormat.Xlsx, false, true)]
        [InlineData(ExcelFileFormat.Xlsx, true, false)]
        [InlineData(ExcelFileFormat.Xlsx, true, true)]
        public async Task SeekableSave_NeverHoldsMoreThanMaxOutputBytes(ExcelFileFormat format, bool unchanged, bool asynchronous) {
            using var created = ExcelDocument.Create();
            created.AddSheet("Data").Cell(1, 1).Value("Bounded");
            using ExcelDocument document = unchanged ? ExcelDocument.Load(new MemoryStream(created.ToBytes(format))) : created;
            var options = new ExcelSaveOptions { Format = format, MaxOutputBytes = 64 };

            using var output = new MemoryStream();
            if (asynchronous) await Assert.ThrowsAnyAsync<IOException>(() => document.SaveAsync(output, options));
            else Assert.ThrowsAny<IOException>(() => document.Save(output, options));
            Assert.InRange(output.Length, 0, 64);
            options.MaxOutputBytes = long.MaxValue;
            document.Save(output, options);
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(output.ToArray()));
            Assert.True(reopened.Sheets[0].TryGetCellText(1, 1, out string text));
            Assert.Equal("Bounded", text);
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xlsx, false)]
        [InlineData(ExcelFileFormat.Xlsx, true)]
        [InlineData(ExcelFileFormat.Xlsb, false)]
        [InlineData(ExcelFileFormat.Xlsb, true)]
        [InlineData(ExcelFileFormat.Xls, false)]
        [InlineData(ExcelFileFormat.Xls, true)]
        public async Task RefusedSave_KeepsTheContentOfAnOpenFile(ExcelFileFormat format, bool asynchronous) {
            byte[] existing = Enumerable.Repeat((byte)7, 200_000).ToArray();
            var table = new System.Data.DataTable("Data");
            table.Columns.Add("Name", typeof(string));
            for (int index = 0; index < 400; index++) table.Rows.Add("Row " + index);
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").InsertDataTable(table);
            string path = Path.Combine(_directoryWithFiles, "OpenFile-" + Guid.NewGuid().ToString("N"));
            File.WriteAllBytes(path, existing);
            var options = new ExcelSaveOptions { Format = format, MaxOutputBytes = 1024 };
            using (var output = new FileStream(path, FileMode.Open, FileAccess.ReadWrite)) {
                if (asynchronous) await Assert.ThrowsAnyAsync<IOException>(() => document.SaveAsync(output, options));
                else Assert.ThrowsAny<IOException>(() => document.Save(output, options));
                output.Position = 0;
                var kept = new byte[existing.Length];
                Assert.Equal(existing.Length, output.Length);
                Assert.Equal(existing.Length, output.Read(kept, 0, kept.Length));
                Assert.Equal(existing, kept);

                options.MaxOutputBytes = long.MaxValue;
                if (asynchronous) await document.SaveAsync(output, options);
                else document.Save(output, options);
            }
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(File.ReadAllBytes(path)));
            Assert.True(reopened.Sheets[0].TryGetCellText(2, 1, out string text));
            Assert.Equal("Row 0", text);
        }

        [Fact]
        public void RefusedTemplateSave_KeepsTheWorkbookType() {
            string path = Path.Combine(_directoryWithFiles, "Refused-" + Guid.NewGuid().ToString("N") + ".xltx");
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("Data").Cell(1, 1).Value("Workbook");
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(created.ToBytes()));
            document.Sheets[0].Cell(2, 1).Value("Edited");
            string before = document.SourceFormatDescriptor.Id;

            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(path, new ExcelSaveOptions { MaxOutputBytes = 64 })).LimitName);

            Assert.Equal(before, document.SourceFormatDescriptor.Id);
            Assert.False(File.Exists(path));
        }

        [Fact]
        public void WriterOptions_RejectStylesThatAreNotDeclared() {
            var styles = new Dictionary<string, ExcelStyleDefinition> { ["Known"] = new ExcelStyleDefinition() };
            Assert.Throws<ArgumentException>(() => new ExcelWriterOptions { DefaultRowStyle = "missing" }.Validate());
            Assert.Throws<ArgumentException>(() => new ExcelWriterOptions { Styles = styles, ColumnStyles = new Dictionary<int, string> { [1] = "missing" } }.Validate());
            new ExcelWriterOptions { Styles = styles, DefaultRowStyle = " known ", ColumnStyles = new Dictionary<int, string> { [2] = "KNOWN" } }.Validate();
        }

        [Fact]
        public void VisualFallbackConversion_HonoursMaxOutputBytes() {
            string source = Path.Combine(_directoryWithFiles, "Fallback-" + Guid.NewGuid().ToString("N") + ".xlsx");
            string destination = Path.ChangeExtension(source, ".xls");
            using (var document = ExcelDocument.Create(source)) {
                ExcelSheet sheet = document.AddSheet("Chart");
                sheet.Cell(1, 1).Value("Quarter");
                sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(
                        new[] { "Q1" }, new[] { new OfficeSeries("Sales", new[] { 10D }) }),
                    new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(280), Height = OfficeLength.Pixels(180) });
                document.Save();
            }

            var options = new ExcelDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.PreferVisual,
                VisualFallbackMaxColumns = 16,
                VisualFallbackMaxRows = 16,
                SaveOptions = new ExcelSaveOptions { MaxOutputBytes = 1024 }
            };
            Assert.ThrowsAny<IOException>(() => ExcelDocument.Convert(source, destination, options));
            options.SaveOptions = new ExcelSaveOptions { Culture = System.Globalization.CultureInfo.InvariantCulture };
            Assert.ThrowsAny<ArgumentException>(() => ExcelDocument.Convert(source, destination, options));
            Assert.False(File.Exists(destination));
        }

        [Fact]
        public void EncryptedRowWriter_AppliesItsOwnLimitToAStream() {
            using var output = new MemoryStream();
            var options = new ExcelWriterOptions { MaxOutputBytes = 4096, SaveOptions = new ExcelSaveOptions { Password = "secret" }, LeaveOpen = true };
            Assert.ThrowsAny<IOException>(() => {
                using var writer = ExcelDocument.CreateWriter(output, options);
                writer.WriteTable("Data", Enumerable.Range(0, 5000), new[] { "Name", "Id" },
                    (row, index) => row.Write("Row " + index).Write(index));
            });
            Assert.Equal(0, output.Length);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void XlsRowWriter_ChecksItsLimitsBeforeChangingTheDestination(bool memoryLimit) {
            byte[] existing = { 1, 2, 3 };
            using var output = new MemoryStream();
            output.Write(existing, 0, existing.Length);
            var save = memoryLimit ? new ExcelSaveOptions { MaxInMemoryPackageBytes = 1024 } : new ExcelSaveOptions { MaxOutputBytes = 1024 };
            Exception error = Assert.ThrowsAny<Exception>(() => {
                using var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = false, SaveOptions = save, Format = ExcelFileFormat.Xls, LeaveOpen = true });
                writer.WriteTable("Data", Enumerable.Range(0, 500), new[] { "Id" }, (row, index) => row.Write(index));
            });
            Assert.Contains(memoryLimit ? nameof(ExcelSaveOptions.MaxInMemoryPackageBytes) : nameof(ExcelSaveOptions.MaxOutputBytes), error.Message);
            Assert.Equal(existing, output.ToArray());
        }

        [Fact]
        public void RowWriter_KeepsAnExistingFileWhenTheNestedOptionsRefuseIt() {
            string path = Path.Combine(_directoryWithFiles, "NestedConflict-" + Guid.NewGuid().ToString("N") + ".xlsx");
            File.WriteAllText(path, "Another creator's file");
            var options = new ExcelWriterOptions { SaveOptions = new ExcelSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }, LeaveOpen = true };
            Assert.ThrowsAny<IOException>(() => ExcelDocument.CreateWriter(path, options));
            Assert.Equal("Another creator's file", File.ReadAllText(path));
        }

        [Fact]
        public void EncryptedStreamSave_ChecksTheEncryptedSize() {
            using var document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("Encrypted");
            long plainLength = document.ToBytes().LongLength;

            using var output = new MemoryStream();
            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(output, new ExcelSaveOptions { Password = "secret", MaxOutputBytes = plainLength + 1 })).LimitName);
            Assert.Equal(0, output.Length);
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xlsx, false)]
        [InlineData(ExcelFileFormat.Xlsx, true)]
        [InlineData(ExcelFileFormat.Xlsb, false)]
        [InlineData(ExcelFileFormat.Xlsb, true)]
        public async Task ForwardOnlyStreamSave_StopsAtMaxOutputBytes(ExcelFileFormat format, bool asynchronous) {
            using var document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("Bounded");
            var options = new ExcelSaveOptions { Format = format, MaxOutputBytes = 64 };
            using var received = new MemoryStream();
            // Compression hides the length and cannot seek, as a network destination would.
            using var destination = new System.IO.Compression.DeflateStream(received, System.IO.Compression.CompressionMode.Compress, leaveOpen: true);

            if (asynchronous) Assert.Equal("MaxOutputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() => document.SaveAsync(destination, options))).LimitName);
            else Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(destination, options)).LimitName);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task TabularXlsbSave_ReportsTheOutputLimitAndNotTheMemoryLimit(bool asynchronous) {
            var table = new System.Data.DataTable("Data");
            table.Columns.Add("Value", typeof(string));
            for (int row = 0; row < 50; row++) table.Rows.Add("Row " + row);
            using var document = ExcelDocument.Create();
            document.AddSheet("Data").InsertDataTable(table);
            var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, MaxOutputBytes = 64 };
            using var destination = new MemoryStream(new byte[] { 1, 2, 3 });

            var error = asynchronous
                ? await Assert.ThrowsAsync<OfficeLimitExceededException>(() => document.SaveAsync(destination, options))
                : Assert.Throws<OfficeLimitExceededException>(() => document.Save(destination, options));
            Assert.Equal("MaxOutputBytes", error.LimitName);
            Assert.Equal(new byte[] { 1, 2, 3 }, destination.ToArray());
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void SeekableStreamSave_NeverHoldsMoreThanMaxOutputBytes(bool inMemory) {
            var table = new System.Data.DataTable("Data");
            table.Columns.Add("Value", typeof(string));
            for (int row = 0; row < 2000; row++) table.Rows.Add(Guid.NewGuid().ToString("N"));
            var dataSet = new System.Data.DataSet();
            dataSet.Tables.Add(table);
            using var document = ExcelDocument.Create();
            document.InsertDataSet(dataSet);

            string path = Path.Combine(_directoryWithFiles, "BoundedStream-" + Guid.NewGuid().ToString("N") + ".xlsx");
            using (Stream destination = inMemory ? new MemoryStream() : File.Create(path)) {
                Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(destination, new ExcelSaveOptions { MaxOutputBytes = 1024 })).LimitName);
                Assert.Equal(0, destination.Length);
            }
            Assert.NotEmpty(document.ToBytes());
        }

        [Fact]
        public void MaxOutputBytes_MeasuresTheFinishedWorkbook() {
            using var source = ExcelDocument.Create();
            ExcelSheet sheet = source.AddSheet("Data");
            sheet.Cell(1, 1).Value(new string('A', 30_000));
            sheet.Cell(2, 1).Value(1d);
            using var stored = new MemoryStream();
            using (var input = new System.IO.Compression.ZipArchive(new MemoryStream(source.ToBytes())))
            using (var output = new System.IO.Compression.ZipArchive(stored, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (var entry in input.Entries) {
                    using Stream from = entry.Open(), to = output.CreateEntry(entry.FullName, System.IO.Compression.CompressionLevel.NoCompression).Open();
                    from.CopyTo(to);
                }
            }

            using var document = ExcelDocument.Load(new MemoryStream(stored.ToArray()));
            document["Data"].Cell(2, 1).Value(2d);
            byte[] saved = document.ToBytes(new ExcelSaveOptions { FastPackageWriter = false, MaxOutputBytes = 16_384 });
            Assert.InRange(saved.Length, 1, 16_384);
        }

        [Fact]
        public void RowWriter_AppliesOrRejectsEverySaveOption() {
            static void Write(ExcelFileFormat format, Stream output, ExcelSaveOptions save) {
                using var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = false, SaveOptions = save, Format = format, LeaveOpen = true });
                writer.WriteTable("Data", Enumerable.Range(0, 3), new[] { "Id" }, (row, index) => row.Write(index));
            }

            using var strict = new MemoryStream();
            Write(ExcelFileFormat.Xlsx, strict, new ExcelSaveOptions { StrictOpenXml = true });
            using (var archive = new System.IO.Compression.ZipArchive(strict, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true))
            using (var reader = new StreamReader(archive.GetEntry("xl/workbook.xml")!.Open())) {
                Assert.Contains("http://purl.oclc.org/ooxml/spreadsheetml/main", reader.ReadToEnd());
            }

            Assert.Throws<NotSupportedException>(() => Write(ExcelFileFormat.Xlsb, new MemoryStream(), new ExcelSaveOptions { StrictOpenXml = true }));
            Assert.Throws<NotSupportedException>(() => Write(ExcelFileFormat.Xlsb, new MemoryStream(), new ExcelSaveOptions { XlsbUseSharedStrings = true }));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RowWriter_StopsAtMaxOutputBytes(bool nestedSaveLimit) {
            var options = nestedSaveLimit
                ? new ExcelWriterOptions { SaveOptions = new ExcelSaveOptions { MaxOutputBytes = 4096 } }
                : new ExcelWriterOptions { MaxOutputBytes = 4096 };
            using var output = new MemoryStream();
            Assert.ThrowsAny<IOException>(() => {
                using var writer = ExcelDocument.CreateWriter(output, options);
                writer.WriteTable("Data", Enumerable.Range(0, 5000), new[] { "Name", "Id" },
                    (row, index) => row.Write("Row " + index).Write(index));
            });
        }

        [Theory]
        [InlineData("not-a-cell")]
        [InlineData("A1048577")]
        public void WriterOptions_RejectAnAddressOutsideTheWorksheet(string address) =>
            Assert.ThrowsAny<ArgumentException>(() => new ExcelWriterOptions { Address = address }.Validate());

        [Fact]
        public void WriterOptionsClone_CopiesPropertyNamesThatDifferOnlyInCase() {
            var options = new ExcelWriterOptions {
                DocumentProperties = new Dictionary<string, object?>(StringComparer.Ordinal) { ["Author"] = "A", ["author"] = "B" }
            };
            Assert.Equal(2, options.Clone().DocumentProperties!.Count);
            Assert.Throws<ArgumentException>(() => ExcelDocument.CreateWriter(new MemoryStream(), options));
        }

        [Fact]
        public void WriterOptionsClone_KeepsItsOwnStylesAndColumnFormats() {
            var culture = new System.Globalization.CultureInfo("en-US");
            var options = new ExcelWriterOptions {
                Styles = new Dictionary<string, ExcelStyleDefinition> { ["body"] = new ExcelStyleDefinition() },
                ColumnFormat = new ExcelColumnFormatPlan().Add("Amount", ExcelNumberPreset.Currency, culture: culture)
            };
            ExcelWriterOptions copy = options.Clone();
            options.Styles["body"].Bold = true;
            options.ColumnFormat.AddFormat("Missing", "0");
            culture.NumberFormat.CurrencySymbol = "ZZZ";

            Assert.False(copy.Styles!["body"].Bold);
            Assert.DoesNotContain("ZZZ", Assert.Single(copy.ColumnFormat!.Rules).ResolveNumberFormat(), StringComparison.Ordinal);

            options.Styles["body"].Indent = -1;
            Assert.Throws<ArgumentOutOfRangeException>(options.Validate);
            copy.Validate();
        }
    }
}

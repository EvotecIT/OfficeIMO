using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_SetHyperlink_ReplacesExistingEntry() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelHyperlinkReplace.xlsx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Links");
                sheet.SetHyperlink(1, 1, "https://initial.example/", display: "First");
                sheet.SetHyperlink(1, 1, "https://final.example/", display: "Second");
                document.Save();
            }

            using (var package = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = package.WorkbookPart!;
                var sheetRef = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name!.Value == "Links");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetRef.Id!);
                var hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault();
                Assert.NotNull(hyperlinks);
                var items = hyperlinks!.Elements<Hyperlink>().ToList();
                Assert.Single(items);
                var hyperlink = items[0];
                Assert.Equal("A1", hyperlink.Reference!.Value);
                var relationships = worksheetPart.HyperlinkRelationships.ToList();
                Assert.Single(relationships);
                Assert.Equal("https://final.example/", relationships[0].Uri.ToString());
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_SetInternalLink_ReplacesExistingEntry() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelInternalLinkReplace.xlsx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Links");
                var target1 = document.AddSheet("Target1");
                var target2 = document.AddSheet("Target2");
                sheet.SetInternalLink(2, 1, target1, "A1", display: "First");
                sheet.SetInternalLink(2, 1, target2, "B5", display: "Second");
                document.Save();
            }

            using (var package = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = package.WorkbookPart!;
                var sheetRef = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name!.Value == "Links");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetRef.Id!);
                var hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault();
                Assert.NotNull(hyperlinks);
                var items = hyperlinks!.Elements<Hyperlink>().ToList();
                Assert.Single(items);
                var hyperlink = items[0];
                Assert.Equal("A2", hyperlink.Reference!.Value);
                Assert.Equal("'Target2'!B5", hyperlink.Location!.Value);
                Assert.Null(hyperlink.Id);
                Assert.Empty(worksheetPart.HyperlinkRelationships);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_SetHyperlinks_WritesTooltips() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelHyperlinkTooltips.xlsx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Links");
                var target = document.AddSheet("Target");
                sheet.SetHyperlink(1, 1, "https://example.org/docs", display: "Docs", style: false, tooltip: "Open external docs");
                sheet.SetInternalLink(2, 1, target, "B2", display: "Jump", style: false, tooltip: "Jump to target cell");
                document.Save();
            }

            using (var package = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = package.WorkbookPart!;
                var sheetRef = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name!.Value == "Links");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetRef.Id!);
                var hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().Single();
                var external = hyperlinks.Elements<Hyperlink>().Single(item => item.Reference!.Value == "A1");
                var internalLink = hyperlinks.Elements<Hyperlink>().Single(item => item.Reference!.Value == "A2");
                Assert.Equal("Open external docs", external.Tooltip!.Value);
                Assert.Equal("Jump to target cell", internalLink.Tooltip!.Value);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var links = document.Sheets.First(sheet => sheet.Name == "Links").GetHyperlinks();
                Assert.Equal("Open external docs", links["A1"].Tooltip);
                Assert.Equal("Jump to target cell", links["A2"].Tooltip);
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_SetHyperlink_PreservesSharedRelationshipForOtherCells() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelHyperlinkSharedRelationship.xlsx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Links");
                sheet.SetHyperlink(1, 1, "https://shared.example/", display: "Primary");
                sheet.SetHyperlink(1, 2, "https://shared.example/", display: "Secondary");
                document.Save();
            }

            using (var package = SpreadsheetDocument.Open(filePath, true)) {
                var workbookPart = package.WorkbookPart!;
                var sheetRef = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name!.Value == "Links");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetRef.Id!);
                var hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().First();
                var items = hyperlinks.Elements<Hyperlink>().ToList();
                Assert.Equal(2, items.Count);
                var sharedId = items[0].Id!.Value;
                var redundantId = items[1].Id!.Value;
                if (!string.Equals(sharedId, redundantId, StringComparison.OrdinalIgnoreCase)) {
                    var redundantRelationship = worksheetPart.HyperlinkRelationships.First(r => r.Id == redundantId);
                    worksheetPart.DeleteReferenceRelationship(redundantRelationship);
                    items[1].Id = sharedId;
                    worksheetPart.Worksheet.Save();
                }
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document.Sheets.First(s => s.Name == "Links");
                sheet.SetHyperlink(1, 1, "https://updated.example/", display: "Updated");
                document.Save();
            }

            using (var package = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = package.WorkbookPart!;
                var sheetRef = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name!.Value == "Links");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetRef.Id!);
                var hyperlinks = worksheetPart.Worksheet.Elements<Hyperlinks>().FirstOrDefault();
                Assert.NotNull(hyperlinks);
                var items = hyperlinks!.Elements<Hyperlink>().ToList();
                Assert.Equal(2, items.Count);

                var a1 = items.First(h => h.Reference!.Value == "A1");
                Assert.Equal("https://updated.example/", worksheetPart.HyperlinkRelationships.First(r => r.Id == a1.Id!.Value).Uri.ToString());

                var b1 = items.First(h => h.Reference!.Value == "B1");
                Assert.False(string.IsNullOrEmpty(b1.Id?.Value));
                var remainingRel = worksheetPart.HyperlinkRelationships.FirstOrDefault(r => r.Id == b1.Id!.Value);
                Assert.NotNull(remainingRel);
                Assert.Equal("https://shared.example/", remainingRel!.Uri.ToString());
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_AddHyperlink_ReplacesLinksAddedEarlierAndMovedByOtherEdits() {
            byte[] saved;
            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("Links");
                for (int row = 1; row <= 300; row++) {
                    sheet.Cell(row, 1).Value(row);
                    sheet.AddHyperlink(row, 2, new Uri("https://example.org/" + row), new ExcelHyperlinkOptions { Display = "Item " + row });
                }

                // A link added a moment ago is replaced.
                sheet.AddHyperlink("b10", new Uri("https://example.org/replaced"), new ExcelHyperlinkOptions { Display = "Replaced" });
                // Edits other than adding a link change the references the next link is checked against.
                Assert.True(sheet.RemoveHyperlink(20, 2));
                sheet.AddHyperlink(20, 2, new Uri("https://example.org/again"));
                sheet.InsertRows(5);
                sheet.AddHyperlink(6, 2, new Uri("https://example.org/moved"), new ExcelHyperlinkOptions { Display = "Moved" });
                sheet.AddHyperlink(302, 2, new Uri("https://example.org/last"));
                saved = document.ToBytes();
            }

            using (var package = SpreadsheetDocument.Open(new MemoryStream(saved), false)) {
                WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
                List<Hyperlink> links = worksheetPart.Worksheet.Descendants<Hyperlink>().ToList();
                Assert.Equal(301, links.Count);
                Assert.Equal(links.Count, links.Select(link => link.Reference!.Value).Distinct(StringComparer.OrdinalIgnoreCase).Count());
                Assert.Equal(links.Count, worksheetPart.HyperlinkRelationships.Count());
            }

            using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
            ExcelSheet linksSheet = reloaded["Links"];
            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = linksSheet.GetHyperlinks();
            Assert.Equal("https://example.org/replaced", hyperlinks["B11"].Target);
            Assert.Equal("https://example.org/again", hyperlinks["B21"].Target);
            Assert.Equal("https://example.org/moved", hyperlinks["B6"].Target);
            Assert.Equal("https://example.org/4", hyperlinks["B4"].Target);
            Assert.Equal("https://example.org/300", hyperlinks["B301"].Target);
            Assert.Equal("https://example.org/last", hyperlinks["B302"].Target);
            Assert.False(hyperlinks.ContainsKey("B5"));
            Assert.Equal("Moved", linksSheet.Cell(6, 2).GetValue<string>());
            Assert.Empty(reloaded.ValidateDocument());
        }

#if EXCEL_PERFORMANCE_EVIDENCE
        [Trait("Category", "Performance")]
        [Trait("Category", "ExcelPerformanceEvidence")]
#endif
        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_AddHyperlink_OnEveryRowDoesNotReadEveryEarlierLink() {
#if EXCEL_PERFORMANCE_EVIDENCE
            const int rows = 40_000;
            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
#else
            const int rows = 500;
#endif
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Links");
            for (int row = 1; row <= rows; row++) {
                sheet.Cell(row, 1).Value("Name " + row);
                sheet.AddHyperlink(row, 2, new Uri("https://example.org/" + row), new ExcelHyperlinkOptions { Display = "Link " + row });
            }
#if EXCEL_PERFORMANCE_EVIDENCE
            stopwatch.Stop();
            Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(5), $"Adding {rows} links took {stopwatch.Elapsed}.");
#endif

            IReadOnlyDictionary<string, ExcelHyperlinkInfo> hyperlinks = sheet.GetHyperlinks();
            Assert.Equal(rows, hyperlinks.Count);
            Assert.Equal("https://example.org/" + rows, hyperlinks["B" + rows].Target);
        }

        [Fact]
        [Trait("Category", "ExcelLinks")]
        public void Excel_HyperlinkWithUnparseableTarget_ReadsAndSavesTheStoredText() {
            // An unclosed IPv6 host does not parse as a URI on any runtime.
            const string Malformed = "http://[bad";
            const string Placeholder = "https://placeholder.example/";
            byte[] source;
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Links").SetHyperlink("A1", Placeholder, "Contact desk");
                source = created.ToBytes();
            }
            Assert.False(Uri.TryCreate(Malformed, UriKind.RelativeOrAbsolute, out _));
            byte[] malformed = ReplaceStoredText(source, Placeholder, Malformed);

            byte[] saved;
            using (var loaded = ExcelDocument.Load(new MemoryStream(malformed))) {
                ExcelSheet sheet = loaded["Links"];
                Assert.Equal(Malformed, sheet.GetHyperlinks()["A1"].Target);
                sheet.Cell(2, 1).Value("Edited");
                saved = loaded.ToBytes();
            }

            using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(Malformed, reloaded["Links"].GetHyperlinks()["A1"].Target);
        }

        private static byte[] ReplaceStoredText(byte[] package, string from, string to) {
            using var output = new MemoryStream();
            using (var source = new System.IO.Compression.ZipArchive(new MemoryStream(package), System.IO.Compression.ZipArchiveMode.Read))
            using (var target = new System.IO.Compression.ZipArchive(output, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (System.IO.Compression.ZipArchiveEntry entry in source.Entries) {
                    using var reader = new StreamReader(entry.Open());
                    string text = reader.ReadToEnd();
                    using var writer = new StreamWriter(target.CreateEntry(entry.FullName).Open());
                    writer.Write(entry.FullName.EndsWith(".rels", StringComparison.Ordinal) ? text.Replace(from, to) : text);
                }
            }
            return output.ToArray();
        }
    }
}

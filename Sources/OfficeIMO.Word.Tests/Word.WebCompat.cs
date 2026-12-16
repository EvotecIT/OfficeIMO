using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("valid", "1800", "2400")]
        [InlineData("missing", "2100", "2100")]
        [InlineData("invalid", "2100", "2100")]
        [InlineData("missing-before", "2100", "2100")]
        [InlineData("missing-after", "2100", "2100")]
        public void NormalizeForOnline_PreservesCompletePhysicalGridAndRepairsMissingGeometry(string geometry, string first, string second) {
            using var document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            table.Edit(raw => {
                raw.GetFirstChild<TableProperties>().TableWidth = new TableWidth { Type = TableWidthUnitValues.Dxa, Width = "7200" };
                TableCell[] cells = raw.Elements<TableRow>().Single().Elements<TableCell>().ToArray();
                cells[0].TableCellProperties.GridSpan = new GridSpan { Val = 2 };
                cells[0].TableCellProperties.TableCellWidth = new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = "4200" };
                cells[1].TableCellProperties.TableCellWidth = new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = "3000" };
            });
            table.GridColumnWidths = new[] { 1800, 2400, 3000 }
                .Select(width => global::OfficeIMO.OfficeLength.Emus((long)width * 635)).ToList();
            table.Edit(raw => {
                if (geometry == "missing") raw.GetFirstChild<TableGrid>().Remove();
                else if (geometry == "invalid") raw.GetFirstChild<TableGrid>().GetFirstChild<GridColumn>().Width = "-1";
                else if (geometry == "missing-before") raw.Elements<TableRow>().Single().TableRowProperties = new TableRowProperties(new GridBefore());
                else if (geometry == "missing-after") raw.Elements<TableRow>().Single().TableRowProperties = new TableRowProperties(new GridAfter());
            });

            document.NormalizeTablesForOnline();
            using var stream = new MemoryStream(document.ToBytes());
            using var saved = WordprocessingDocument.Open(stream, false);
            Table output = saved.MainDocumentPart.Document.Body.Elements<Table>().Single();
            Assert.Equal(new[] { first, second, "3000" }, output.GetFirstChild<TableGrid>().Elements<GridColumn>().Select(column => column.Width.Value));
            Assert.Equal(2, output.Elements<TableRow>().Single().Elements<TableCell>().First().TableCellProperties.GridSpan.Val.Value);
        }

        [Fact]
        public void Test_NormalizeTablesForOnline_UpdatesBodyHeaderAndFooterTables() {
            using var document = WordDocument.Create();
            var bodyTable = document.AddTable(2, 2);
            bodyTable.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(5000) * 635)));

            var header = document.Sections[0].PageSetup.Header;
            var headerTable = header.AddTable(1, 2);
            headerTable.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(4000) * 635)));

            var footer = document.Sections[0].PageSetup.Footer;
            var footerTable = footer.AddTable(1, 2);
            footerTable.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(4000) * 635)));

            document.NormalizeTablesForOnline();
            using var saved = new MemoryStream();
            document.Save(saved);

            var bodyGrid = WordPartXml.Body(document).Descendants<TableGrid>().FirstOrDefault();
            Assert.NotNull(bodyGrid);
            Assert.Equal(2, bodyGrid!.Elements<GridColumn>().Count());

            var headerGrid = WordPartXml.Headers(document)
                .SelectMany(part => part.Descendants<TableGrid>())
                .FirstOrDefault();
            Assert.NotNull(headerGrid);
            Assert.Equal(2, headerGrid!.Elements<GridColumn>().Count());

            var footerGrid = WordPartXml.Footers(document)
                .SelectMany(part => part.Descendants<TableGrid>())
                .FirstOrDefault();
            Assert.NotNull(footerGrid);
            Assert.Equal(2, footerGrid!.Elements<GridColumn>().Count());
        }

        [Fact]
        public void Test_NormalizeTablesForOnline_ConvertsMergedCellsAndNormalizesNestedTables() {
            using var document = WordDocument.Create();

            var bodyTable = document.AddTable(2, 3);
            bodyTable.Width = WordTableWidth.Percent((5000) / 50d);
            bodyTable.Rows[0].Cells[0].Paragraphs[0].Text = "Merged";
            bodyTable.Rows[0].Cells[1].Paragraphs[0].Text = "Removed after merge";
            bodyTable.Rows[0].Cells[0].MergeHorizontally(1, copyParagraphs: true);

            var nestedTable = bodyTable.Rows[1].Cells[0].AddTable(1, 3);
            nestedTable.Width = WordTableWidth.Percent((5000) / 50d);
            nestedTable.Rows[0].Cells[0].Paragraphs[0].Text = "Nested merged";
            nestedTable.Rows[0].Cells[1].Paragraphs[0].Text = "Nested hidden";
            nestedTable.Rows[0].Cells[0].MergeHorizontally(1, copyParagraphs: true);

            var header = document.Sections[0].PageSetup.Header;
            var headerTable = header.AddTable(1, 3);
            headerTable.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(4500) * 635)));
            headerTable.Rows[0].Cells[0].Paragraphs[0].Text = "Header merged";
            headerTable.Rows[0].Cells[1].Paragraphs[0].Text = "Header hidden";
            headerTable.Rows[0].Cells[0].MergeHorizontally(1, copyParagraphs: true);

            document.NormalizeTablesForOnline();
            using var saved = new MemoryStream();
            document.Save(saved);

            var bodyMergedTable = WordPartXml.Body(document)
                .Descendants<Table>()
                .First(table => !table.Ancestors<TableCell>().Any());
            AssertMergedTable(bodyMergedTable, expectedGridColumns: 3);

            var nestedTableXml = WordPartXml.Body(document)
                .Descendants<Table>()
                .First(table => table.Ancestors<TableCell>().Any());
            AssertMergedTable(nestedTableXml, expectedGridColumns: 3);

            var hostCellMargins = nestedTableXml.Ancestors<TableCell>().First().TableCellProperties?.TableCellMargin;
            Assert.Equal("72", hostCellMargins?.TopMargin?.Width?.Value);
            Assert.Equal("72", hostCellMargins?.BottomMargin?.Width?.Value);

            var headerMergedTable = WordPartXml.Headers(document)
                .SelectMany(part => part.Descendants<Table>())
                .First();
            AssertMergedTable(headerMergedTable, expectedGridColumns: 3);
        }

        [Theory]
        [InlineData(0, 240, "0", "240")]
        [InlineData(120, 0, "120", "0")]
        [InlineData(0, null, "0", "72")]
        [InlineData(null, 240, "72", "240")]
        public void Test_NormalizeTablesForOnline_PreservesExplicitNestedHostMargins(
            int? top, int? bottom, string expectedTop, string expectedBottom) {
            using var document = WordDocument.Create();
            WordTableCell host = document.AddTable(1, 1).Rows[0].Cells[0];
            WordTable nested = host.AddTable(1, 1);
            nested.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
            host.PaddingTop= top.HasValue ? global::OfficeIMO.OfficeLength.Points((checked((short)top.Value)) / 20D) : null;
            host.PaddingBottom= bottom.HasValue ? global::OfficeIMO.OfficeLength.Points((checked((short)bottom.Value)) / 20D) : null;

            document.NormalizeTablesForOnline();
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var package = WordprocessingDocument.Open(saved, false);
            Table nestedXml = Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<Table>(),
                table => table.Ancestors<TableCell>().Any());
            TableCellMargin? margins = nestedXml.Ancestors<TableCell>().First().TableCellProperties?.TableCellMargin;

            Assert.Equal(expectedTop, margins?.TopMargin?.Width?.Value);
            Assert.Equal(expectedBottom, margins?.BottomMargin?.Width?.Value);
            Assert.Equal(TableWidthUnitValues.Dxa, margins?.TopMargin?.Type?.Value);
            Assert.Equal(TableWidthUnitValues.Dxa, margins?.BottomMargin?.Type?.Value);
        }

        [Fact]
        public void Test_NormalizeTablesForOnline_PreservesExplicitNestedTableTopBorderSuppression() {
            using var document = WordDocument.Create();
            WordTable nested = document.AddTable(1, 1).Rows[0].Cells[0].AddTable(1, 1);
            nested.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
            nested.StyleDetails!.CustomBorders(topStyle: WordBorderStyle.Nil);

            document.NormalizeTablesForOnline();
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var package = WordprocessingDocument.Open(saved, false);
            Table nestedXml = Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<Table>(),
                table => table.Ancestors<TableCell>().Any());
            TableCell cell = Assert.Single(Assert.Single(nestedXml.Elements<TableRow>()).Elements<TableCell>());

            Assert.Equal(BorderValues.Nil, nestedXml.GetFirstChild<TableProperties>()?.TableBorders?.TopBorder?.Val?.Value);
            Assert.Null(cell.TableCellProperties?.TableCellBorders?.TopBorder);
        }

        [Fact]
        public void Test_NormalizeTablesForOnline_PreservesExplicitNestedCellTopBorderSuppression() {
            using var document = WordDocument.Create();
            WordTable nested = document.AddTable(1, 1).Rows[0].Cells[0].AddTable(1, 2);
            nested.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
            nested.Rows[0].Cells[0].Borders.TopStyle = WordBorderStyle.Nil;

            document.NormalizeTablesForOnline();
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var package = WordprocessingDocument.Open(saved, false);
            Table nestedXml = Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<Table>(),
                table => table.Ancestors<TableCell>().Any());
            TableCell[] cells = Assert.Single(nestedXml.Elements<TableRow>()).Elements<TableCell>().ToArray();

            Assert.Equal(2, cells.Length);
            Assert.Equal(BorderValues.Nil, cells[0].TableCellProperties?.TableCellBorders?.TopBorder?.Val?.Value);
            Assert.Equal(BorderValues.Single, cells[1].TableCellProperties?.TableCellBorders?.TopBorder?.Val?.Value);
            Assert.Equal(4U, cells[1].TableCellProperties?.TableCellBorders?.TopBorder?.Size?.Value);
        }

        [Fact]
        public void Test_SaveWithoutChanges_KeepsStoredNestedTables() {
            byte[] stored;
            using (var document = WordDocument.Create()) {
                document.AddTable(1, 1).Rows[0].Cells[0].AddTable(1, 1);
                using var created = new MemoryStream();
                document.Save(created);
                stored = created.ToArray();
            }
            // Word Online normalization gives the host cell vertical margins; the stored document has none.
            using (var editable = new MemoryStream()) {
                editable.Write(stored, 0, stored.Length);
                using (var package = WordprocessingDocument.Open(editable, true)) {
                    TableCell host = package.MainDocumentPart!.Document.Body!.Descendants<Table>()
                        .Single(table => table.Ancestors<TableCell>().Any()).Ancestors<TableCell>().First();
                    host.TableCellProperties?.TableCellMargin?.Remove();
                }
                stored = editable.ToArray();
            }

            byte[] untouched;
            using (var document = WordDocument.Load(new MemoryStream(stored))) {
                using var saved = new MemoryStream();
                document.Save(saved);
                untouched = saved.ToArray();
            }
            byte[] read;
            using (var document = WordDocument.Load(new MemoryStream(stored))) {
                Assert.Equal(2, document.Tables.Count + document.Tables[0].NestedTables.Count);
                using var saved = new MemoryStream();
                document.Save(saved);
                read = saved.ToArray();
            }

            Assert.Equal(stored, untouched);
            using var reloaded = WordprocessingDocument.Open(new MemoryStream(read), false);
            Table nested = reloaded.MainDocumentPart!.Document.Body!.Descendants<Table>().Single(table => table.Ancestors<TableCell>().Any());
            Assert.Null(nested.Ancestors<TableCell>().First().TableCellProperties?.TableCellMargin);
        }

        private static void AssertMergedTable(Table table, int expectedGridColumns) {
            var firstRowCells = table.Elements<TableRow>().First().Elements<TableCell>().ToList();
            Assert.Equal(expectedGridColumns - 1, firstRowCells.Count);
            Assert.Equal(expectedGridColumns, table.GetFirstChild<TableGrid>()?.Elements<GridColumn>().Count());

            var mergedCellProperties = firstRowCells[0].TableCellProperties;
            Assert.Equal(2, (int?)mergedCellProperties?.GetFirstChild<GridSpan>()?.Val?.Value);
            Assert.DoesNotContain(table.Descendants<HorizontalMerge>(), merge => merge.Val?.Value == MergedCellValues.Continue);
        }
    }
}

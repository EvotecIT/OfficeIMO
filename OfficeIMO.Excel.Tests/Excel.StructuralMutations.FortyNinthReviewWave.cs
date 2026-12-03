using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_InCellImageLookup_SelectsRichValueRecordInsideMetadataBlock() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Images").SetInCellImage(1, 1, TinyPng, altText: "Later rich-value record");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Metadata metadata = package.WorkbookPart!.CellMetadataPart!.Metadata!;
                MetadataTypes types = metadata.MetadataTypes!;
                types.Append(new MetadataType {
                    Name = "OTHER",
                    MinSupportedVersion = 120000U,
                    Copy = true
                });
                types.Count = (uint)types.Elements<MetadataType>().Count();
                MetadataBlock block = Assert.Single(metadata.GetFirstChild<ValueMetadata>()!
                    .Elements<MetadataBlock>());
                block.PrependChild(new MetadataRecord {
                    TypeIndex = types.Count!.Value,
                    Val = 0U
                });
                metadata.Save();
            });
            ExcelSheet sheet = document.Sheets.Single();

            ExcelInCellImage image = Assert.Single(sheet.GetInCellImages());

            Assert.Equal("A1", image.CellReference);
            Assert.Equal("Later rich-value record", image.AltText);
            Assert.Equal(TinyPng, image.Bytes);
        }

        [Fact]
        public async Task Test_ModernChartProperties_WaitForWorkbookWriter() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            ExcelModernChart chart = sheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d }) }),
                1,
                1,
                ExcelModernChartType.Funnel)
                .SetTitle("Pipeline");

            IReadOnlyList<string?> values = await AssertWorkbookReadWaitsForWriter(
                document,
                () => new string?[] { chart.Name, chart.ChartType.ToString(), chart.Title },
                "modern chart property");

            Assert.Equal(new[] { chart.Name, chart.ChartType.ToString(), "Pipeline" }, values);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_RangeCopies_AllocateUniqueFloatingImageNames(bool transpose) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.Cell(1, 1).SetValue("source");
            sheet.AddImage(1, 1, TinyPng, new OfficeIMO.Excel.ExcelImageOptions { Name = "Logo" });

            if (transpose) sheet.Range("A1").TransposeTo("B2");
            else sheet.Range("A1").CopyTo("B2");

            ExcelImage[] images = sheet.Images.OrderBy(image => image.RowIndex).ToArray();
            Assert.Equal(2, images.Length);
            Assert.Equal(2, images.Select(image => image.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count());
            Assert.All(images, image => Assert.NotNull(sheet.GetImage(image.Name)));
        }

        [Fact]
        public void Test_MutationRollback_RestoresFormulaLifecycleBaselines() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Calc");
            sheet.Cell(1, 1).SetValue(1d);
            sheet.Cell(1, 2).SetFormula("A1+1");
            ExcelGridCell formula = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B1");
            formula.ValueText = "2";
            formula.ValueType = ExcelCellValueType.Number;
            formula.CellFormula!.CalculateCell = false;
            document.MarkFormulaSheetRecalculated(
                sheet.WorksheetPart.Uri,
                document.CaptureFormulaInputMutationVersion());
            Assert.False(Assert.Single(sheet.GetFormulaCells()).State.HasFlag(ExcelFormulaState.Dirty));

            Assert.Throws<InvalidOperationException>(() => sheet.ApplyTransactionalMutation(_ => {
                sheet.Cell(1, 1).SetValue(5d);
                sheet.Cell(1, 3).SetFormula("A1+2");
                throw new InvalidOperationException("Rollback probe");
            }, new ExcelMutationPlanOptions(), CancellationToken.None));

            Assert.Equal(1d, sheet.Cell(1, 1).GetValue<double>());
            ExcelFormulaCellInfo restored = Assert.Single(sheet.GetFormulaCells());
            Assert.Equal("B1", restored.CellReference);
            Assert.True(restored.State.HasFlag(ExcelFormulaState.Evaluated));
            Assert.False(restored.State.HasFlag(ExcelFormulaState.Dirty));
        }

        [Fact]
        public void Test_TableResize_RelocatesTotalsCommentsAndHyperlinks() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 1).SetValue("Region");
            originalSheet.Cell(1, 2).SetValue("Amount");
            originalSheet.Cell(2, 1).SetValue("East");
            originalSheet.Cell(2, 2).SetValue(10d);
            originalSheet.AddTable("A1:B4", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Table table = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table!;
                table.TotalsRowShown = true;
                table.TotalsRowCount = 1U;
                table.AutoFilter!.Reference = "A1:B3";
                table.Save();
            });
            ExcelSheet sheet = document.Sheets.Single();
            sheet.Cell(4, 1).SetValue("Total");
            sheet.Cell(4, 2).SetFormula("SUBTOTAL(109,Sales[Amount])");
            sheet.SetComment("A4", "Legacy total", "Tester");
            sheet.AddThreadedComment("B4", "Threaded total", "Tester");
            sheet.SetHyperlinkReference(4, 1, "https://example.test/total", style: false);

            sheet.ResizeTable("Sales", "A1:B6");

            Assert.Equal("A6", Assert.Single(sheet.GetComments()).CellReference);
            Assert.Equal("B6", Assert.Single(sheet.GetThreadedComments()).CellReference);
            Assert.Equal("A6", Assert.Single(sheet.GetHyperlinks()).Key);
            Assert.False(sheet.HasComment(4, 1));
            Assert.DoesNotContain(sheet.GetThreadedComments(), comment => comment.CellReference == "B4");
            Assert.Single(sheet.SdkWorksheetPart().HyperlinkRelationships);
        }

        [Fact]
        public void Test_LineAndScatterChartAuthoring_UsesStraightSegments() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Charts");
            var data = new ExcelChartData(
                new[] { "1", "2", "3" },
                new[] { new ExcelChartSeries("Series", new[] { 1d, 3d, 2d }) });

            sheet.AddChart(OfficeChartType.Line, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
            sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 18, Column = 5 });

            using var snapshot = SdkPackageSnapshot.Open(document);
            DrawingsPart drawings = snapshot.Worksheet("Charts").DrawingsPart!;
            C.LineChartSeries line = Assert.Single(drawings.ChartParts
                .SelectMany(part => part.ChartSpace.Descendants<C.LineChartSeries>()));
            C.ScatterChartSeries scatter = Assert.Single(drawings.ChartParts
                .SelectMany(part => part.ChartSpace.Descendants<C.ScatterChartSeries>()));
            Assert.False(line.GetFirstChild<C.Smooth>()!.Val!.Value);
            Assert.False(scatter.GetFirstChild<C.Smooth>()!.Val!.Value);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}

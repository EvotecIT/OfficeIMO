using System.Diagnostics;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
#if EXCEL_PERFORMANCE_EVIDENCE
        [Trait("Category", "Performance")]
        [Trait("Category", "ExcelPerformanceEvidence")]
#endif
        [Fact]
        public void Test_StructuralRows_ChartCachePlanningRemainsLinearForSharedFormulaParent() {
#if EXCEL_PERFORMANCE_EVIDENCE
            const int formulaCount = 32_000;
#else
            const int formulaCount = 8;
#endif
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            CreateChartOwner(created, "Summary");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                ChartPart chartPart = Assert.Single(package.WorkbookPart!.WorksheetParts.Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts);
                C.Formula template = chartPart.ChartSpace.Descendants<C.Formula>().First();
                OpenXmlCompositeElement reference = Assert.IsAssignableFrom<OpenXmlCompositeElement>(template.Parent);
                reference.RemoveAllChildren();
                for (int index = 0; index < formulaCount; index++) {
                    reference.Append(new C.Formula("Summary!A1:A2"));
                }
                Assert.Equal(formulaCount, reference.Elements<C.Formula>().Count());
            });
            ExcelSheet data = document["Data"];

#if EXCEL_PERFORMANCE_EVIDENCE
            var stopwatch = Stopwatch.StartNew();
#endif
            ExcelRowMutationPlan plan = data.PlanInsertRows(
                5,
                options: new ExcelMutationPlanOptions {
                    MaximumScannedElements = formulaCount + 1_000
                });
#if EXCEL_PERFORMANCE_EVIDENCE
            stopwatch.Stop();
#endif

#if EXCEL_PERFORMANCE_EVIDENCE
            Assert.True(
                stopwatch.Elapsed < TimeSpan.FromSeconds(5),
                $"Chart mutation planning exceeded the linear-time budget: {stopwatch.Elapsed}.");
#endif
            Assert.True(plan.ScannedElements <= formulaCount + 1_000);
        }
    }
}

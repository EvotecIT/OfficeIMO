using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_FormulaEvaluator_IndependentChainsRespectBudgetAndRecover() {
            // Dependency-budget evidence needs a known sufficient caller stack.
            // Small-stack safety is exercised separately below on every runtime.
            Exception? failure = null;
            var worker = new System.Threading.Thread(() => {
                try {
                    string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "dependency-conformance.xlsx");
                    string path = Path.Combine(_directoryWithFiles, "DependencyConformance.xlsx");
                    File.Copy(source, path);
                    var producer = new Dictionary<string, string?>();
                    using (var original = ExcelDocument.Load(source)) {
                        foreach (var cell in original.InspectFormulas().Formulas)
                            producer.Add(cell.CellReference, cell.CachedValue);
                        Assert.Equal(600, producer.Count);
                        Assert.Equal("301", producer["A301"]);
                        Assert.Equal("301", producer["B1"]);
                    }
                    using (var document = ExcelDocument.Load(path)) {
                        Assert.Equal(300, document.InspectFormulas().DependencyGraph.MaxDependencyDepth);
                        document.Calculation.MaxDependencyDepth = 256;
                        int boundedCount = document.Calculate();
                        Assert.Equal(512, boundedCount);
                        foreach (var cell in document.InspectFormulas().Formulas) {
                            int row = int.Parse(cell.CellReference.Substring(1));
                            int depth = cell.CellReference[0] == 'A' ? row - 1 : 301 - row;
                            // A formula past the budget keeps the value it was loaded with and is marked for Excel.
                            Assert.Equal(producer[cell.CellReference], cell.CachedValue);
                            if (depth > 256) Assert.True(cell.IsDirty);
                        }
                        document.Calculation.MaxDependencyDepth = 320;
                        Assert.Equal(600, document.Calculate());
                        foreach (var cell in document.InspectFormulas().Formulas)
                            Assert.Equal(producer[cell.CellReference], cell.CachedValue);
                        document.Save();
                        Assert.Empty(document.ValidateDocument());
                    }
                    using var reopened = ExcelDocument.Load(path);
                    foreach (var cell in reopened.InspectFormulas().Formulas)
                        Assert.Equal(producer[cell.CellReference], cell.CachedValue);
                    // Calculation options are an in-memory policy; reload uses the default, which has no limit.
                    Assert.Equal(600, reopened.Calculate());
                } catch (Exception exception) { failure = exception; }
            }, 8 * 1024 * 1024);
            worker.Start();
            worker.Join();
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }

        [Fact]
        public void Test_FormulaEvaluator_IndependentCycleIsReportedAndDoesNotPoisonOtherCells() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "circular-conformance.xlsx");
            string path = Path.Combine(_directoryWithFiles, "CircularConformance.xlsx");
            File.Copy(source, path);
            using (var document = ExcelDocument.Load(path)) {
                var original = document.InspectFormulas().Formulas.ToDictionary(cell => cell.CellReference, cell => cell.Formula);
                var cached = document.InspectFormulas().Formulas.ToDictionary(cell => cell.CellReference, cell => cell.CachedValue);
                var graph = document.InspectFormulas().DependencyGraph;
                Assert.Equal(new[] { "Circular!A1", "Circular!B1" }, Assert.Single(graph.CircularReferences).References);
                Assert.Null(graph.FindNode("Circular", "C1")!.DependencyDepth);
                Assert.False(graph.FindNode("Circular", "C1")!.IsCircular);
                Assert.Throws<InvalidOperationException>(() => document.InspectFormulas().EnsureNoDependencyIssues());
                Assert.Equal(1, document.Calculate());
                foreach (var cell in document.InspectFormulas().Formulas) {
                    Assert.Equal(original[cell.CellReference], cell.Formula);
                    if (cell.CellReference == "D1") Assert.Equal("42", cell.CachedValue);
                    else {
                        Assert.Equal(cached[cell.CellReference], cell.CachedValue);
                        Assert.True(cell.IsDirty);
                    }
                }
                document.Save();
                Assert.Empty(document.ValidateDocument());
            }
            using var reopened = ExcelDocument.Load(path);
            Assert.Single(reopened.InspectFormulas().DependencyGraph.CircularReferences);
            Assert.Equal(3, reopened.InspectFormulas().Formulas.Count(cell => cell.IsDirty));
            Assert.Equal("42", reopened.InspectFormulas().Formulas.Single(cell => cell.CellReference == "D1").CachedValue);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        public void Test_FormulaEvaluator_ComposedDependenciesRespectCallerStack(bool crossSheet, bool parentheses) {
            Exception? failure = null;
            var worker = new System.Threading.Thread(() => {
                try {
                    using var document = ExcelDocument.Create();
                    var first = document.AddSheet("First");
                    var second = crossSheet ? document.AddSheet("Second") : first;
                    // More composed levels than this stack could hold if each cell calculated the next one recursively.
                    const int cells = 120;
                    int nesting = parentheses ? 70 : 50;
                    for (int row = 1; row <= cells; row++) {
                        var sheet = row % 2 == 0 ? second : first;
                        var next = row % 2 == 0 ? first : second;
                        string child = row == cells ? "1" : next.Name + "!A" + (row + 1);
                        string prefix = parentheses ? new string('(', nesting) : string.Concat(Enumerable.Repeat("ABS(", nesting));
                        sheet.Cell(row, 1).Formula(prefix + child + new string(')', nesting));
                    }
                    first.Cell(1, 2).Formula("40+2");
                    Assert.Equal(cells + 1, document.Calculate());
                    Assert.True(first.TryGetCachedFormulaValue(1, 2, out string? unrelated));
                    Assert.Equal("42", unrelated);
                    var guarded = document.InspectFormulas().Formulas.Where(cell => cell.CellReference != "B1").ToArray();
                    Assert.All(guarded, cell => Assert.Equal("1", cell.CachedValue));
                    Assert.Equal(cells, guarded.Length);
                    Assert.All(guarded, cell => Assert.False(string.IsNullOrEmpty(cell.Formula)));
                } catch (Exception exception) { failure = exception; }
            }, 1024 * 1024);
            worker.Start();
            worker.Join();
            Assert.Null(failure);
        }
    }
}

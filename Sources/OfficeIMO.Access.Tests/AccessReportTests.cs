using System.Globalization;
using System.Threading;
using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessReportTests {
        private static readonly CultureInfo Culture = CultureInfo.InvariantCulture;
        private static readonly DateTime Clock = new(2025, 1, 23);

        private static AccessDocument Create(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = schema.Tables.Add("Items");
            items.Columns.Add("Batch", AccessDataType.Int32);
            items.Columns.Add("Units", AccessDataType.Int32);
            items.Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var columns = app.Tables["Items"].Columns;
            app.Reports.Add("Summary", new AccessDesign("Items")
                .PageSections(480, 360).Label("Title", "Summary", 0, 0, 1200, 360, AccessSection.PageHeader)
                .GroupBy(columns["Batch"], 480, 480)
                .TextBox("Number", columns["Batch"], 0, 0, 900, 360, AccessSection.GroupHeader)
                .TextBox("Product", columns["Item"], 0, 0, 900, 360)
                .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), 1000, 0, 900, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"), 0, 0, 900, 360, AccessSection.GroupFooter)
                .CalculatedTextBox("Records", AccessExpression.Parse("=Count(*)"), 1000, 0, 900, 360, AccessSection.GroupFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            return AccessDocument.Load(stream);
        }

        private static AccessRowValues Row(int? batch, int? units) =>
            new() { ["batch"] = batch, ["Units"] = units, ["Item"] = "Długopis" };

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReopenedReportStreamsNullAndIntegerGroupsAndSnapshotsItsLayout(AccessFileFormat format) {
            AccessReportPlan plan;
            using (var app = Create(format)) {
                var report = app.Reports["Summary"];
                plan = report.PrepareReport();
                report.SetCaption("Changed", "Title");
                app.Macros.Add("StopReview", AccessMacroAction.StopMacro);
                report.SetEventBinding(AccessEventKind.Open, "StopReview");
                Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            }
            Assert.Equal("Summary", plan.Definition.Children.Single(x => x.Name == "PageHeaderSection").Children.Single().Caption);
            var rows = new[] { Row(null, null), Row(1, 3), Row(1, -2), Row(5, 8) };
            var sections = plan.Evaluate("items", rows, Culture, Clock).ToArray();
            Assert.Equal(new[] { AccessSection.GroupHeader, AccessSection.Detail, AccessSection.GroupFooter,
                AccessSection.GroupHeader, AccessSection.Detail, AccessSection.Detail, AccessSection.GroupFooter,
                AccessSection.GroupHeader, AccessSection.Detail, AccessSection.GroupFooter }, sections.Select(x => x.Section));
            Assert.Null(sections[2].Values["Total"]);
            Assert.Equal(1, sections[2].Values["Records"]);
            Assert.Equal(1, sections[3].Values["Number"]);
            Assert.Equal("Długopis", sections[4].Values["Product"]);
            Assert.Equal(6, sections[4].Values["Doubled"]);
            Assert.Equal(1d, sections[6].Values["Total"]);
            Assert.Equal(2, sections[6].Values["Records"]);
            Assert.Equal(5, sections[9].GroupKey);
            Assert.Equal(8d, sections[9].Values["Total"]);
            Assert.Empty(plan.Evaluate("Items", Array.Empty<AccessRowValues>(), Culture, Clock));
        }

        [Fact]
        public void UngroupedReportsBindCallerValuesAndRejectUnresolvedOrInteractiveLayouts() {
            using var app = Create(AccessFileFormat.Accdb);
            var unbound = app.Reports.Add("NoData", new AccessDesign("Empty"));
            Assert.Throws<NotSupportedException>(() => unbound.PrepareReport());
            var layout = new AccessDesign("Products").Label("Title", "Product", 0, 0, 900, 360)
                .TextBox("Product", app.Tables["Items"].Columns["Item"], 1000, 0, 900, 360);
            var plan = app.Reports.Add("Products", layout).PrepareReport();
            var detail = Assert.Single(plan.Evaluate("Items", new[] { new AccessRowValues { ["Item"] = "Pear" } }, Culture, Clock));
            Assert.Equal(AccessSection.Detail, detail.Section);
            Assert.Equal("Product", detail.Values["Title"]);
            Assert.Equal("Pear", detail.Values["Product"]);
            layout.Button("Run", "Run", 2000, 0, 900, 360);
            var interactive = app.Reports.Add("Interactive", layout);
            Assert.Throws<NotSupportedException>(() => interactive.PrepareReport());
        }

        [Fact]
        public void RejectsWrongSourcesUnsortedOrMissingValuesAndCancelsBeforeReadingAhead() {
            using var app = Create(AccessFileFormat.Accdb);
            var plan = app.Reports["Summary"].PrepareReport();
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Other", Array.Empty<AccessRowValues>(), Culture, Clock).ToArray());
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Items", new[] { Row(2, 1), Row(null, 2) }, Culture, Clock).ToArray());
            var invalid = Row(1, 1);
            invalid["Units"] = "1";
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Items", new[] { invalid }, Culture, Clock).ToArray());
            invalid.Remove("Units");
            Assert.Throws<KeyNotFoundException>(() => plan.Evaluate("Items", new[] { invalid }, Culture, Clock).ToArray());
            IEnumerable<AccessRowValues> Rows() {
                yield return Row(2, 3);
                throw new InvalidOperationException("Read past cancellation.");
            }
            using var stop = new CancellationTokenSource();
            using var reader = plan.Evaluate("Items", Rows(), Culture, Clock, stop.Token).GetEnumerator();
            Assert.True(reader.MoveNext());
            Assert.True(reader.MoveNext());
            stop.Cancel();
            Assert.Throws<OperationCanceledException>(() => reader.MoveNext());
        }
    }
}

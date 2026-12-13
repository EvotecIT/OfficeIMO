using OfficeIMO.Drawing;
using System.Xml.Linq;
using System.Globalization;
using System.Threading;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessReportPaginationTests {
        private static readonly CultureInfo Culture = CultureInfo.InvariantCulture;
        private static readonly DateTime Clock = new(2025, 1, 23);

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DetailKeepTogetherSurvivesEditsAndControlsBlankTailPagination(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Example", 2400, 600).Bind(app.Tables["Items"])
                .Label("Note", "Text", 100, 50, 1000, 200).KeepDetailTogether();
            Assert.Throws<ArgumentException>(() => app.Forms.Add("Invalid", design));
            app.Reports.Add("Listing", design);
            CheckSaved(true);
            app.Reports["Listing"].EditLayout(l => l.KeepDetailTogether(false));
            CheckSaved(false);
            app.Reports["Listing"].EditLayout(l => l.KeepDetailTogether());
            CheckSaved(true);

            void CheckSaved(bool enabled) {
                using var output = new MemoryStream();
                app.Save(output);
                output.Position = 0;
                using var saved = AccessDocument.Load(output);
                var plan = saved.Reports["Listing"].PrepareReport();
                Assert.Equal(enabled, plan.KeepDetailTogether);
                var paper = new AccessReportPageSettings(2600, 1200, 100, 100, 100, 100);
                var pages = plan.Paginate("Items", new[] { Row(1), Row(2) }, Culture, Clock, paper).ToArray();
                Assert.Equal(enabled ? 2 : 1, pages.Length);
                Assert.Equal(new[] { 100, enabled ? 100 : 700 }, pages.SelectMany(p => p.Sections).Select(s => s.Top));
            }
        }

        [Fact]
        public void CompactBoundLabelsRepeatForSuppliedRowsAndRetainTheDesktopStyle() {
            using var db = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", "designer-jet4.mdb"));
            var report = db.Reports["BoundReport"];
            var plan = report.PrepareReport();
            Assert.True(plan.KeepDetailTogether);
            Assert.True(db.Capabilities.Single(c => c.Operation == "report.evaluate").IsSupported);
            Assert.True(db.Capabilities.Single(c => c.Operation == "report.render").IsSupported);
            Assert.Empty(plan.RequiredFields);
            var rows = new[] { new AccessRowValues(), new AccessRowValues(), new AccessRowValues() };
            var paper = report.ReadPageSettings();
            Assert.Empty(plan.Paginate("Contacts", Array.Empty<AccessRowValues>(), Culture, Clock, paper));
            Assert.Throws<ArgumentException>(() => plan.Paginate("Other", rows, Culture, Clock, paper).ToArray());
            var pages = plan.Paginate("Contacts", rows, Culture, Clock, paper).ToArray();
            Assert.Equal(2, pages.Length);
            Assert.Equal(new[] { 360, 1494, 7446, 15346 }, pages[0].Sections.Select(s => s.Top));
            Assert.Equal(new[] { 360, 1494, 15346 }, pages[1].Sections.Select(s => s.Top));
            var grid = new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360,
                new AccessReportColumns(2, AccessReportColumnOrder.AcrossThenDown, 300, 120, 5000, 1800));
            var sheet = Assert.Single(plan.Paginate("Contacts", rows, Culture, Clock, grid));
            Assert.Equal(new[] { 360, 5660, 360 }, sheet.Sections.Where(s => s.Content.Section == AccessSection.Detail).Select(s => s.Left));
            foreach (var page in pages.Append(sheet)) {
                Assert.Equal("Aptos", page.DefaultFont.FamilyName);
                Assert.Equal(11, page.DefaultFont.Size);
                var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(page.CreateDrawing()));
                var labels = svg.Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).ToArray();
                Assert.Equal(page.Sections.Count - 2, labels.Length);
                Assert.All(labels, label => {
                    Assert.Equal("Synthetic report output", label.Value);
                    Assert.Equal("#2D7FCF", label.Attribute("fill")!.Value);
                });
            }
            Assert.False(db.IsModified);
            report.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            Assert.False(db.Capabilities.Single(c => c.Operation == "report.render").IsSupported);
        }

        [Theory]
        [InlineData("objects-jet4.mdb", "#2D7FCF")]
        [InlineData("objects-ace12.accdb", "#666666")]
        public void DesktopStaticReportUsesSavedGeometryAndLabelStyleWithoutFetchingRows(string fixture, string color) {
            using var db = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Application", fixture));
            var report = db.Reports["FixtureReport"];
            Assert.True(db.Capabilities.Single(c => c.Operation == "report.render").IsSupported);
            Assert.False(db.Capabilities.Single(c => c.Operation == "report.evaluate").IsSupported);
            var paper = report.ReadPageSettings();
            var page = report.CreateUnboundReportPage(paper);
            Assert.Equal(new[] { AccessSection.PageHeader, AccessSection.Detail, AccessSection.PageFooter },
                page.Sections.Select(p => p.Content.Section));
            Assert.Equal(new[] { 360, 1494, 15346 }, page.Sections.Select(p => p.Top));
            Assert.Equal("Aptos", page.DefaultFont.FamilyName);
            Assert.Equal(11, page.DefaultFont.Size);
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(page.CreateDrawing()));
            var label = Assert.Single(svg.Descendants(XName.Get("text", "http://www.w3.org/2000/svg")));
            Assert.Equal("Synthetic report output", label.Value);
            Assert.Equal(color, label.Attribute("fill")!.Value);
            Assert.False(db.IsModified);
            report.SetCaption("Revised", "Label0");
            Assert.Equal("Synthetic report output", page.Sections[1].Content.Values["Label0"]);
            using var output = new MemoryStream();
            db.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = copy.Reports["FixtureReport"];
            var revised = saved.CreateUnboundReportPage(saved.ReadPageSettings());
            Assert.Equal("Revised", revised.Sections[1].Content.Values["Label0"]);
            Assert.Equal(page.DefaultFont, revised.DefaultFont);
            Assert.Equal(page.Sections.Select(p => p.Top), revised.Sections.Select(p => p.Top));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void UnboundLabelsFitOnePageAndRejectDataOrEventDependencies(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var report = app.Reports.Add("Notice", new AccessDesign("Notice", 2400, 420)
                .Label("Message", "Closed", 0, 0, 1200, 360));
            var paper = new AccessReportPageSettings(2600, 620, 100, 100, 100, 100);
            var detail = Assert.Single(report.CreateUnboundReportPage(paper).Sections);
            Assert.Equal(100, detail.Top);
            Assert.Equal("Closed", detail.Content.Values["Message"]);
            Assert.Throws<ArgumentException>(() => report.CreateUnboundReportPage(
                new AccessReportPageSettings(2600, 619, 100, 100, 100, 100)));
            Assert.Throws<OperationCanceledException>(() => report.CreateUnboundReportPage(paper, cancellationToken: new CancellationToken(true)));
            var bound = app.Reports.Add("Stock", new AccessDesign("Stock", 2400, 420)
                .TextBox("UnitCount", app.Tables["Items"].Columns["Units"], 0, 0, 1200, 360));
            Assert.Throws<NotSupportedException>(() => bound.CreateUnboundReportPage(paper));
            report.SetEventBinding(AccessEventKind.Open, "=Len(1)");
            Assert.Throws<NotSupportedException>(() => report.CreateUnboundReportPage(paper));
        }

        private static AccessReportPlan Plan(bool headings, bool totals, int controlHeight = 360) {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Items", 2400, 420)
                .TextBox("Quantity", app.Tables["Items"].Columns["Units"], 0, 0, 1200, controlHeight);
            if (headings) design.PageSections(240, 240)
                .Label("Title", "Stock", 0, 0, 1200, 240, AccessSection.PageHeader)
                .Label("Note", "Warehouse", 0, 0, 1200, 240, AccessSection.PageFooter);
            if (totals) design.ReportSections(300, 360)
                .Label("Cover", "Summary", 0, 0, 1200, 300, AccessSection.ReportHeader)
                .CalculatedTextBox("Grand", AccessExpression.Parse("=Sum([Units])"), 0, 0, 1200, 360, AccessSection.ReportFooter);
            return app.Reports.Add("Inventory", design).PrepareReport();
        }

        private static AccessRowValues Row(int units) => new AccessRowValues { ["Units"] = units };

        [Theory]
        [InlineData(AccessGroupKeepTogether.None, 1100, 3)]
        [InlineData(AccessGroupKeepTogether.WithFirstDetail, 1100, 2)]
        [InlineData(AccessGroupKeepTogether.WithFirstDetail, 1600, 4)]
        [InlineData(AccessGroupKeepTogether.WholeGroup, 1600, 2)]
        [InlineData(AccessGroupKeepTogether.WholeGroup, 1740, 5)]
        public void GroupBreaksRespectAvailableSpaceAndKeepAllRecords(AccessGroupKeepTogether keep, int height, int firstCount) {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var field = app.Tables["Items"].Columns["Units"];
            var design = new AccessDesign("Items", 2400, 420)
                .GroupBy(field, 240, keepTogether: keep)
                .Label("Title", "Batch", 0, 0, 1200, 240, AccessSection.GroupHeader)
                .TextBox("Quantity", field, 0, 0, 1200, 420);
            var plan = app.Reports.Add("Inventory", design).PrepareReport();
            Assert.Equal(keep, plan.KeepTogether);
            var paper = new AccessReportPageSettings(2800, height + 240, 200, 120, 200, 120);
            var pages = plan.Paginate("Items", new[] { Row(1), Row(2), Row(2) }, Culture, Clock, paper).ToArray();
            Assert.Equal(firstCount, pages[0].Sections.Count);
            Assert.Equal(new object?[] { 1, 1, 2, 2, 2 }, pages.SelectMany(p => p.Sections).Select(s => s.Content.GroupKey));
        }

        [Fact]
        public void PlacesReportHeadingBeforePageHeadingAndKeepsTotalOnLastPage() {
            var plan = Plan(true, true);
            var paper = new AccessReportPageSettings(2800, 1560, 200, 120, 200, 120);
            var pages = plan.Paginate("Items", new[] { Row(2), Row(3), Row(5) }, Culture, Clock, paper).ToArray();
            Assert.Equal(new[] { 1, 2, 3 }, pages.Select(p => p.Number));
            Assert.Equal(new[] { 120, 420, 660, 1200 }, pages[0].Sections.Select(p => p.Top));
            Assert.Equal("Summary", pages[0].Sections[0].Content.Values["Cover"]);
            Assert.Equal(new[] { 120, 360, 780, 1200 }, pages[1].Sections.Select(p => p.Top));
            Assert.Equal(10d, pages[2].Sections[1].Content.Values["Grand"]);
            Assert.All(pages, page => {
                Assert.Equal("Stock", page.Sections.Single(s => s.Content.Section == AccessSection.PageHeader).Content.Values["Title"]);
                var bottom = page.Sections.Last();
                Assert.Equal("Warehouse", bottom.Content.Values["Note"]);
                Assert.Equal(1200, bottom.Top);
            });
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void OnlyBlankSpaceCanCrossThePageBoundary(bool headings) {
            var paper = new AccessReportPageSettings(2400, headings ? 1280 : 800, 0, 0, 0, 0);
            var plan = Plan(headings, false);
            var pages = plan.Paginate("Items", new[] { Row(1), Row(2), Row(3) }, Culture, Clock, paper).ToArray();
            Assert.Equal(2, pages.Length);
            var details = pages.SelectMany(p => p.Sections).Where(p => p.Content.Section == AccessSection.Detail).ToArray();
            Assert.Equal(new[] { 1, 2, 3 }, details.Select(p => (int)p.Content.Values["Quantity"]!));
            Assert.Equal(380, details[1].Height);
            Assert.Equal((headings ? 240 : 0) + 40, details[2].Top);
            Assert.Single(plan.Paginate("Items", new[] { Row(1), Row(2) }, Culture, Clock, paper));
            var tall = Plan(headings, false, 400);
            Assert.Equal(2, tall.Paginate("Items", new[] { Row(1), Row(2) }, Culture, Clock, paper).Count());
            Assert.Empty(plan.Paginate("Items", Array.Empty<AccessRowValues>(), Culture, Clock, paper));
        }

        [Fact]
        public void DrawingsUsePhysicalMarginsAndSuppliedValuesWithoutRunningEvents() {
            using var schema = AccessDocument.Create();
            var items = schema.Tables.Add("Items");
            items.Columns.Add("Item", AccessDataType.ShortText);
            items.Columns.Add("Ready", AccessDataType.Boolean);
            using var app = schema.BuildApplication();
            var fields = app.Tables["Items"].Columns;
            var report = app.Reports.Add("Stock", new AccessDesign("Items", 3600, 600)
                .TextBox("Product", fields["Item"], 120, 60, 2000, 360)
                .CheckBox("Available", fields["Ready"], 2600, 60, 300, 300));
            Assert.True(app.Capabilities.Single(c => c.Operation == "report.render").IsSupported);
            var plan = report.PrepareReport();
            var paper = new AccessReportPageSettings(4200, 1600, 300, 180, 300, 180);
            var rows = new[] {
                new AccessRowValues { ["Item"] = "One & two", ["Ready"] = true },
                new AccessRowValues { ["Item"] = null, ["Ready"] = false }
            };
            var page = Assert.Single(plan.Paginate("Items", rows, Culture, Clock, paper));
            rows[0]["Item"] = "Changed";
            report.SetEventBinding(AccessEventKind.Open, "=Len(1)");
            Assert.False(app.Capabilities.Single(c => c.Operation == "report.render").IsSupported);
            Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            var drawing = page.CreateDrawing(new OfficeFontInfo("Calibri", 10));
            Assert.Equal(210, drawing.Width);
            Assert.Equal(80, drawing.Height);
            var frame = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
            Assert.Equal(21, frame.X);
            Assert.Equal(12, frame.Y);
            Assert.Equal(100, frame.ClipPath.Width);
            // Access prints the glyph at the control origin even in a larger box.
            var boxes = drawing.Elements.OfType<OfficeDrawingShape>().Where(b => b.X == 145).ToArray();
            Assert.Equal(3, boxes.Length);
            Assert.Equal(new[] { 12d, 12d, 42d }, boxes.Select(b => b.Y));
            Assert.All(boxes, box => {
                Assert.Equal(8.25, box.Shape.Width);
                Assert.Equal(8.25, box.Shape.Height);
            });
            Assert.Equal(OfficeShapeKind.Path, boxes[1].Shape.Kind);
            XNamespace ns = "http://www.w3.org/2000/svg";
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
            var label = Assert.Single(svg.Descendants(ns + "text"));
            Assert.Equal("One & two", label.Value);
            Assert.Contains("font-feature-settings:\"kern\" 0", (string?)label.Attribute("style") ?? "");
            Assert.Throws<OperationCanceledException>(() => page.CreateDrawing(cancellationToken: new CancellationToken(true)));
        }

        [Theory]
        [InlineData(AccessReportColumnOrder.AcrossThenDown)]
        [InlineData(AccessReportColumnOrder.DownThenAcross)]
        public void ColumnsPlaceRecordsAndDrawingsInPrintOrderAcrossPages(AccessReportColumnOrder order) {
            var plan = Plan(true, false);
            var sheet = new AccessReportPageSettings(5200, 1580, 100, 100, 100, 100,
                new AccessReportColumns(2, order, columnSpacing: 200, rowSpacing: 60));
            var pages = plan.Paginate("Items", Enumerable.Range(1, 7).Select(Row), Culture, Clock, sheet).ToArray();
            Assert.Equal(2, pages.Length);
            var expected = order == AccessReportColumnOrder.AcrossThenDown
                ? new[] { (100, 340), (2700, 340), (100, 820), (2700, 820) }
                : new[] { (100, 340), (100, 820), (2700, 340), (2700, 820) };
            int value = 0;
            foreach (var page in pages) {
                var details = page.Sections.Where(p => p.Content.Section == AccessSection.Detail).ToArray();
                Assert.Equal(expected.Take(page.Number == 1 ? 4 : 3), details.Select(p => (p.Left, p.Top)));
                Assert.Equal((100, 100), (page.Sections[0].Left, page.Sections[0].Top));
                var footer = page.Sections.Last();
                Assert.Equal((100, 1240), (footer.Left, footer.Top));
                foreach (var placement in details) Assert.Equal(++value, placement.Content.Values["Quantity"]);
                var frames = page.CreateDrawing().Elements.OfType<OfficeDrawingGroup>().ToArray();
                Assert.Equal(page.Sections.Select(p => (p.Left / 20d, p.Top / 20d)), frames.Select(f => (f.X, f.Y)));
            }
            Assert.Equal(7, value);
        }

        [Theory]
        [InlineData(2240, 1, 1540)]
        [InlineData(2239, 2, 340)]
        public void ReportTotalFollowsDeepestOccupiedCellEvenWhenGridIsFull(int height, int pageCount, int totalTop) {
            var plan = Plan(true, true);
            var sheet = new AccessReportPageSettings(5200, height, 100, 100, 100, 100,
                new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross, 200, 60));
            var pages = plan.Paginate("Items", Enumerable.Range(1, 4).Select(Row), Culture, Clock, sheet).ToArray();
            Assert.Equal(pageCount, pages.Length);
            Assert.Equal(AccessSection.ReportHeader, pages[0].Sections[0].Content.Section);
            Assert.Equal(400, pages[0].Sections[1].Top);
            var total = Assert.Single(pages.Last().Sections, p => p.Content.Section == AccessSection.ReportFooter);
            Assert.Equal((100, totalTop), (total.Left, total.Top));
            Assert.Equal(10d, total.Content.Values["Grand"]);
        }

        [Fact]
        public void ColumnLayoutStartsANewGridAfterATitleOnlyPage() {
            var sheet = new AccessReportPageSettings(4800, 660, 0, 0, 0, 0,
                new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross));
            var pages = Plan(false, true).Paginate("Items", new[] { Row(2), Row(3) }, Culture, Clock, sheet).ToArray();
            Assert.Equal(3, pages.Length);
            Assert.Equal(AccessSection.ReportHeader, Assert.Single(pages[0].Sections).Content.Section);
            Assert.Equal(new[] { (0, 0), (2400, 0) }, pages[1].Sections.Select(p => (p.Left, p.Top)));
            Assert.Equal(5d, Assert.Single(pages[2].Sections).Content.Values["Grand"]);
        }

        private static AccessReportPlan Grouped(AccessGroupKeepTogether keep, int labelWidth = 1200) {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var field = app.Tables["Items"].Columns["Units"];
            return app.Reports.Add("Grouped", new AccessDesign("Items", 2400, 420)
                .PageSections(200, 200)
                .Label("PageTitle", "Inventory", 0, 0, 2400, 200, AccessSection.PageHeader)
                .Label("Note", "Warehouse", 0, 0, 2400, 200, AccessSection.PageFooter)
                .GroupBy(field, 240, 200, keep)
                .Label("Batch", "Batch", 0, 0, labelWidth, 240, AccessSection.GroupHeader)
                .TextBox("Quantity", field, 0, 0, 1200, 360)
                .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"), 0, 0, 1200, 200,
                    AccessSection.GroupFooter)).PrepareReport();
        }

        [Theory]
        [InlineData(AccessReportColumnOrder.DownThenAcross)]
        [InlineData(AccessReportColumnOrder.AcrossThenDown)]
        public void GroupedColumnsKeepSubtotalsWithRecordsAndRepeatPageSections(AccessReportColumnOrder order) {
            var plan = Grouped(AccessGroupKeepTogether.WholeGroup);
            var paper = new AccessReportPageSettings(2700, 1820, 100, 100, 100, 100,
                new AccessReportColumns(2, order, 100, 60, 1200, 360));
            var pages = plan.Paginate("Items", new[] { Row(1), Row(1), Row(3) }, Culture, Clock, paper).ToArray();
            bool across = order == AccessReportColumnOrder.AcrossThenDown;
            Assert.Equal(across ? 2 : 1, pages.Length);
            foreach (var page in pages) {
                Assert.Equal(AccessSection.PageHeader, page.Sections.First().Content.Section);
                Assert.Equal(AccessSection.PageFooter, page.Sections.Last().Content.Section);
                Assert.Equal(1520, page.Sections.Last().Top);
                Assert.Equal(page.Sections.Count, page.CreateDrawing().Elements.OfType<OfficeDrawingGroup>().Count());
            }
            var body = pages.SelectMany(p => p.Sections.Skip(1).Take(p.Sections.Count - 2)).ToArray();
            Assert.Equal(across
                ? new[] { (100, 300), (100, 540), (1400, 540), (100, 900), (100, 300), (100, 540), (100, 900) }
                : new[] { (100, 300), (100, 540), (100, 960), (100, 1320), (1400, 300), (1400, 540), (1400, 900) },
                body.Select(p => (p.Left, p.Top)));
            Assert.Equal(new object?[] { 2d, 3d }, body.Where(p => p.Content.Section == AccessSection.GroupFooter)
                .Select(p => p.Content.Values["Total"]));
        }

        [Fact]
        public void VerticalGroupsRequireNarrowBandsAndMoveTheFirstDetailWithItsHeading() {
            var paper = new AccessReportPageSettings(2500, 1700, 0, 0, 0, 0,
                new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross, 100, int.MaxValue, 1200, 360));
            var rows = new[] { Row(1), Row(2), Row(2) };
            Assert.Throws<ArgumentException>(() => Grouped(AccessGroupKeepTogether.None, 1201)
                .Paginate("Items", rows, Culture, Clock, paper).ToArray());
            var pages = Grouped(AccessGroupKeepTogether.WithFirstDetail)
                .Paginate("Items", rows, Culture, Clock, paper).ToArray();
            Assert.Equal(2, pages.Length);
            Assert.Equal(new[] { (0, 200), (0, 440), (0, 800), (1300, 200), (1300, 440) },
                pages[0].Sections.Skip(1).Take(5).Select(p => (p.Left, p.Top)));
            Assert.Equal(4d, pages[1].Sections[2].Content.Values["Total"]);
        }

        [Fact]
        public void ColumnGeometryIsCheckedBeforeReadingAndFullSheetsStreamWithoutReadAhead() {
            var plan = Plan(false, false);
            int reads = 0;
            IEnumerable<AccessRowValues> Rows() {
                while (true) yield return Row(++reads);
            }
            AccessReportPageSettings Sheet(AccessReportColumns columns) =>
                new AccessReportPageSettings(2500, 360, 0, 0, 0, 0, columns);
            const AccessReportColumnOrder order = AccessReportColumnOrder.AcrossThenDown;
            foreach (var invalid in new[] {
                new AccessReportColumns(2, order, 101, 0, 1200, 360),
                new AccessReportColumns(2, order, 0, 0, 1199, 360),
                new AccessReportColumns(2, order, 0, 0, 1200, 359),
                new AccessReportColumns(int.MaxValue, order, int.MaxValue, 0, int.MaxValue, 360)
            }) Assert.Throws<ArgumentException>(() => plan.Paginate("Items", Rows(), Culture, Clock, Sheet(invalid)).ToArray());
            Assert.Equal(0, reads);
            var sheet = Sheet(new AccessReportColumns(2, order, 100, int.MaxValue, 1200, 360));
            Assert.Empty(plan.Paginate("Items", Array.Empty<AccessRowValues>(), Culture, Clock, sheet));
            using var stop = new CancellationTokenSource();
            using var pages = plan.Paginate("Items", Rows(), Culture, Clock, sheet, stop.Token).GetEnumerator();
            Assert.True(pages.MoveNext());
            Assert.Equal(2, reads);
            Assert.Equal((1300, 360), (pages.Current.Sections[1].Left, pages.Current.Sections[1].Height));
            stop.Cancel();
            Assert.Throws<OperationCanceledException>(() => pages.MoveNext());
            Assert.Equal(2, reads);
        }

        [Fact]
        public void RejectsExcessivePageContentBeforeReturningThePage() {
            var plan = Plan(false, false);
            var sheet = new AccessReportPageSettings(2400, 420 * 5001, 0, 0, 0, 0);
            Assert.Throws<InvalidOperationException>(() => plan.Paginate("Items", Enumerable.Repeat(Row(1), 5001),
                Culture, Clock, sheet).ToArray());
            var grid = new AccessReportPageSettings(4800, 420 * 2501, 0, 0, 0, 0,
                new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross));
            Assert.Throws<InvalidOperationException>(() => plan.Paginate("Items", Enumerable.Repeat(Row(1), 5001),
                Culture, Clock, grid).ToArray());
        }

        [Fact]
        public void InvalidPaperFailsBeforeReadingAndCancellationStopsFurtherPages() {
            var plan = Plan(true, false);
            var paper = new AccessReportPageSettings(2400, 900, 0, 0, 0, 0);
            int reads = 0;
            IEnumerable<AccessRowValues> Rows() {
                for (int i = 1; i <= 10; i++) {
                    reads++;
                    yield return Row(i);
                }
            }
            Assert.Throws<ArgumentOutOfRangeException>(() => new AccessReportPageSettings(2400, 900, 1, 0, int.MaxValue, 0));
            Assert.Throws<ArgumentException>(() => plan.Paginate("Items", Rows(), Culture, Clock,
                new AccessReportPageSettings(2400, 900, 1, 0, 0, 0)).ToArray());
            Assert.Throws<ArgumentException>(() => plan.Paginate("Items", Rows(), Culture, Clock,
                new AccessReportPageSettings(2400, 900, 0, 0, 0, 1)).ToArray());
            Assert.Equal(0, reads);
            using var stop = new CancellationTokenSource();
            using var pages = plan.Paginate("Items", Rows(), Culture, Clock, paper, stop.Token).GetEnumerator();
            Assert.True(pages.MoveNext());
            Assert.Equal(2, reads);
            stop.Cancel();
            Assert.Throws<OperationCanceledException>(() => pages.MoveNext());
            Assert.Equal(2, reads);
        }
    }
}

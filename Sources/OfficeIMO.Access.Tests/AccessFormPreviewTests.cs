using System.Globalization;
using System.Threading;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessFormPreviewTests {
        private static readonly DateTime Clock = new(2025, 1, 23);

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void StoredLayoutPreviewValidatesBindingsWithoutApplyingEventEffects(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            using var app = model.BuildApplication();
            var form = app.Forms.Add("Entry", new AccessDesign("Product").Button("Done", "Close", 100, 100, 1200, 360));
            string expected = OfficeDrawingSvgExporter.ToSvg(form.CreateFormPreview());
            var macro = app.Macros.Add("Notice", AccessMacroAction.MessageBox("Private argument"), AccessMacroAction.StopMacro);
            form.BindMacro(AccessEventKind.Click, macro, "Done");
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nCancel = True\r\nEnd Sub\r\n");
            form.BindProcedure(AccessEventKind.Open);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var saved = copy.Forms["Entry"];
            string Preview() => OfficeDrawingSvgExporter.ToSvg(saved.CreateFormPreview(mode: AccessFormPreviewMode.StoredLayout));
            Assert.Throws<NotSupportedException>(() => saved.CreateFormPreview());
            Assert.Throws<ArgumentOutOfRangeException>(() => saved.CreateFormPreview(mode: (AccessFormPreviewMode)99));
            Assert.Equal(expected, Preview());
            Assert.False(copy.IsModified);
            using (copy.BeginUpdate()) {
                saved.SetEventBinding(AccessEventKind.Click, "Unresolved", "Done");
                Assert.Throws<NotSupportedException>(() => Preview());
            }
            using (copy.BeginUpdate()) {
                saved.SetEventBinding(AccessEventKind.Open, null);
                Assert.Throws<NotSupportedException>(() => Preview());
            }
            Assert.Equal(expected, Preview());
            Assert.False(copy.IsModified);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void StoredLayoutPreviewRepeatsOnlyTheSuppliedRecordsOnContinuousForms(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Items").Columns.Add("DisplayName", AccessDataType.ShortText, 50);
            using var app = model.BuildApplication();
            var form = app.Forms.Add("Listing", new AccessDesign("Items", 4800, 600).FormView(AccessFormView.Continuous)
                .TextBox("ItemText", app.Tables["Items"].Columns["DisplayName"], 100, 100, 2500, 360));
            form.BindMacro(AccessEventKind.AfterUpdate, app.Macros.Add("Browse", AccessMacroAction.FindNext), "ItemText");
            var rows = new[] { new AccessRowValues { ["DisplayName"] = "One" }, new AccessRowValues { ["DisplayName"] = "Two" } };
            Assert.Throws<NotSupportedException>(() => form.CreateContinuousFormPreview("Items", rows, CultureInfo.InvariantCulture, Clock));
            var drawing = form.CreateContinuousFormPreview("Items", rows, CultureInfo.InvariantCulture, Clock,
                mode: AccessFormPreviewMode.StoredLayout);
            var text = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing)).Descendants(XName.Get("text", "http://www.w3.org/2000/svg"));
            Assert.Equal(new[] { "One", "Two" }, text.Select(t => t.Value));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, "designer-jet4.mdb")]
        [InlineData(AccessFileFormat.Accdb, "designer-ace12.accdb")]
        public void NewLookupRetainsDesktopPropertyTypesAndBindsSuppliedLabelsAfterEditing(AccessFileFormat format, string fixture) {
            using var reference = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", fixture));
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Contacts").Columns.Add("GroupId", AccessDataType.Int32);
            var names = model.Tables.Add("Groups").Columns;
            names.AddAutoNumber("Id");
            names.Add("Label", AccessDataType.ShortText, 50);
            names.Add("Other", AccessDataType.ShortText, 50);
            using var app = model.BuildApplication();
            var groups = app.Tables["Groups"].Columns;
            var key = app.Tables["Contacts"].Columns["GroupId"];
            AccessDesign Layout() => new AccessDesign("Members", 7200, 1800)
                .ComboBox("Choice", key, groups["Id"], groups["Label"], 120, 1320, 3000, 360)
                .TextBox("Number", key, 120, 120, 3000, 360).TabOrder("Number", "Choice");
            Assert.Throws<NotSupportedException>(() => app.Reports.Add("Invalid", Layout()));
            var form = app.Forms.Add("Members", Layout());
            AccessDesignerNode Lookup(AccessDesigner host) => host.Definition!.Children.Single(n => n.Name == "Detail")
                .Children.Single(n => n.NativeKind == 111);
            var desktop = Lookup(reference.Forms["BoundForm1"]);
            var created = Lookup(form);
            foreach (var property in desktop.Properties.Where(p => p.NativeCode is not (0 or 159 or 379))) {
                var saved = Assert.Single(created.Properties, p => p.NativeId == property.NativeId);
                Assert.Equal((property.NativeCode, property.NativeType, property.NativeDefaultWidth),
                    (saved.NativeCode, saved.NativeType, saved.NativeDefaultWidth));
                if (property.NativeCode is not (20 or 91 or 376)) Assert.Equal(property.Value, saved.Value);
            }
            Assert.Equal(new[] { "Number", "Choice" }, form.GetTabOrder());
            using (app.BeginUpdate()) {
                form.SetComboBoxRowSource("Choice", groups["Id"], groups["Other"]);
                Assert.Equal("SELECT [Id], [Other] FROM [Groups]; ", Lookup(form).RowSource);
            }
            Assert.Equal("SELECT [Id], [Label] FROM [Groups]; ", Lookup(form).RowSource);
            Assert.Throws<ArgumentException>(() => form.SetComboBoxRowSource("Choice", groups["Id"], names["Other"]));
            form.SetComboBoxRowSource("Choice", groups["Id"], groups["Other"]);
            form.SetControlBounds("Choice", 160, 800, 2400, 360);
            form.EditLayout(layout => layout.TabOrder("Choice", "Number"));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var editor = copy.Forms["Members"];
            Assert.Equal(new[] { "Choice", "Number" }, editor.GetTabOrder());
            Assert.Equal(160, Lookup(editor).Left);
            Assert.Equal("GroupId", Lookup(editor).ControlSource);
            var fields = copy.Tables["Groups"].Columns;
            var labels = new Dictionary<int, string?> { [7] = "Łódź" };
            string[] Preview(params AccessComboBoxLookup[] maps) => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(
                editor.CreateFormPreview("Contacts", new AccessRowValues { ["GroupId"] = 7 }, CultureInfo.InvariantCulture,
                    Clock, lookups: maps))).Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            Assert.Equal(new[] { "7", "7" }, Preview());
            Assert.Throws<ArgumentException>(() => Preview(new AccessComboBoxLookup(fields["Id"], fields["Label"], labels)));
            Assert.Equal(new[] { "Łódź", "7" }, Preview(new AccessComboBoxLookup(fields["Id"], fields["Other"], labels)));
        }

        [Fact]
        public void MultipleComboPreviewsResolveBySourceAndLeaveUnmappedKeysVisible() {
            using var document = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", "designer-jet4.mdb"));
            document.Forms["BoundForm1"].CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            document.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var form = document.Forms["BoundForm2"];
            var fields = document.Tables["Contacts"].Columns;
            var groups = document.Tables["Groups"].Columns;
            form.EditLayout(l => l.ComboBox("Person", fields["GroupId"], fields["Id"], fields["DisplayName"], 120, 1920, 3000, 360)
                .ComboBox("OtherGroup", fields["GroupId"], groups["Id"], groups["Label"], 120, 2520, 3000, 360));
            var person = new AccessComboBoxLookup(fields["Id"], fields["DisplayName"], new Dictionary<int, string?> { [7] = "Sam" });
            var group = new AccessComboBoxLookup(groups["Id"], groups["Label"], new Dictionary<int, string?> { [7] = "Sales" });
            var row = new AccessRowValues { ["DisplayName"] = "Example", ["GroupId"] = 7 };
            string[] Preview(params AccessComboBoxLookup[] maps) => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(
                form.CreateFormPreview("Contacts", row, CultureInfo.InvariantCulture, Clock, lookups: maps)))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            Assert.Equal(new[] { "Caption 1", "Example", "Sales", "Sam", "Sales" }, Preview(person, group));
            Assert.Equal(new[] { "Caption 1", "Example", "Sales", "7", "Sales" }, Preview(group));
            Assert.Throws<ArgumentException>(() => Preview(group, group));
        }

        [Fact]
        public void UnknownExpandedComboMetadataBlocksPreview() {
            var bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", "designer-ace12.accdb"));
            byte[] marker = { 0x32, 1, 0, 0, 0, 0, 3, 0, 0, 0, 4, 0, 0, 0, 4, 0, 0, 0, 255, 255, 255, 255 };
            for (int i = 0; i <= bytes.Length - marker.Length; i++)
                if (bytes[i] == marker[0] && bytes.Skip(i).Take(marker.Length).SequenceEqual(marker))
                    bytes[i + marker.Length - 1] = 0;
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var form = document.Forms["BoundForm2"];
            Assert.False(document.Capabilities.Single(c => c.Operation == "form.preview").IsSupported);
            Assert.Throws<NotSupportedException>(() => form.CreateFormPreview("Contacts",
                new AccessRowValues { ["DisplayName"] = "Example", ["GroupId"] = 42 }, CultureInfo.InvariantCulture, Clock));
        }

        [Theory]
        [InlineData("designer-jet4.mdb", AccessFormatProfile.Jet4)]
        [InlineData("designer-ace12.accdb", AccessFormatProfile.Ace14)]
        public void DesktopPreviewUsesOnlyCallerValuesAndChecksLookupIdentity(string fixture, AccessFormatProfile profile) {
            using var document = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", fixture));
            Assert.Equal(profile, document.Profile);
            var form = document.Forms["BoundForm2"];
            var groups = document.Tables["Groups"].Columns;
            var row = new AccessRowValues { ["DisplayName"] = "Example", ["GroupId"] = 42 };
            var labels = new Dictionary<int, string?> { [42] = "Łódź & North", [7] = null };
            var lookup = new AccessComboBoxLookup(groups["Id"], groups["Label"], labels);
            string[] Preview(AccessComboBoxLookup? map = null) => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(
                form.CreateFormPreview("Contacts", row, CultureInfo.InvariantCulture, Clock, lookups: map == null ? null : new[] { map })))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();

            Assert.Equal(new[] { "Caption 1", "Example", "42" }, Preview());
            Assert.Equal(new[] { "Caption 1", "Example", "Łódź & North" }, Preview(lookup));
            Assert.Throws<ArgumentException>(() => Preview(new AccessComboBoxLookup(
                document.Tables["Contacts"].Columns["Id"], groups["Label"], labels)));
            row["GroupId"] = 8;
            Assert.Throws<KeyNotFoundException>(() => Preview(lookup));
            labels[8] = new string('x', groups["Label"].MaxLength!.Value + 1);
            Assert.Throws<ArgumentException>(() => Preview(lookup));
            row["GroupId"] = 7;
            Assert.Equal(new[] { "Caption 1", "Example" }, Preview(lookup));
            row["GroupId"] = null;
            Assert.Equal(new[] { "Caption 1", "Example" }, Preview(lookup));
            Assert.False(document.IsModified);
            Assert.True(document.Capabilities.Single(c => c.Operation == "form.preview").IsSupported);
            if (profile == AccessFormatProfile.Ace14) {
                Assert.Throws<NotSupportedException>(() => document.Forms["BoundForm1"].CreateFormPreview(
                    "Contacts", row, CultureInfo.InvariantCulture, Clock, lookups: new[] { lookup }));
                return;
            }
            var contacts = document.Tables["Contacts"].Columns;
            form.SetComboBoxRowSource("GroupChoice2", contacts["Id"], contacts["DisplayName"]);
            Assert.Throws<ArgumentException>(() => Preview(lookup));
            row["GroupId"] = 42;
            Assert.Equal(new[] { "Caption 1", "Example", "Łódź & North" },
                Preview(new AccessComboBoxLookup(contacts["Id"], contacts["DisplayName"], labels)));
            form.CodeBehind("Private Sub Title2_Click()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Title2");
            Assert.Throws<NotSupportedException>(() => Preview(lookup));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DirectNumericControlsKeepTypesAndUseCultureOnlyForDisplay(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var columns = model.Tables.Add("Samples").Columns;
            columns.Add("Distance", AccessDataType.Double);
            columns.Add("ZoneId", AccessDataType.Byte);
            columns.Add("ShiftId", AccessDataType.Int16);
            using var app = model.BuildApplication();
            var fields = app.Tables["Samples"].Columns;
            var layout = new AccessDesign("Readings", 7200, 480)
                .TextBox("Reading", fields["Distance"], 0, 0, 2200, 360)
                .TextBox("Zone", fields["ZoneId"], 2400, 0, 2200, 360)
                .TextBox("Shift", fields["ShiftId"], 4800, 0, 2200, 360);
            var form = app.Forms.Add("Entry", layout);
            form.BindTextBox("Reading", fields["ShiftId"]);
            form.BindTextBox("Reading", fields["Distance"]);
            var report = app.Reports.Add("Listing", layout);
            report.BindTextBox("Zone", fields["Distance"]);
            report.BindTextBox("Zone", fields["ZoneId"]);
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var plan = copy.Reports["Listing"].PrepareReport();
            var paper = new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360);
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NumberDecimalSeparator = ",";
            var row = new AccessRowValues { ["Distance"] = -12.375d, ["ZoneId"] = byte.MaxValue, ["ShiftId"] = short.MinValue };
            var values = Assert.Single(plan.Evaluate("Samples", new[] { row }, culture, Clock)).Values;
            Assert.Equal(-12.375d, values["Reading"]);
            Assert.Equal(255, values["Zone"]);
            Assert.Equal(-32768, values["Shift"]);
            static string[] Text(OfficeDrawing drawing) => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            var expected = new[] { "-12,375", "255", "-32768" };
            Assert.Equal(expected, Text(copy.Forms["Entry"].CreateFormPreview("Samples", row, culture, Clock)));
            var page = Assert.Single(plan.Paginate("Samples", new[] { row }, culture, Clock, paper));
            Assert.Equal(expected, Text(page.CreateDrawing()));
            row["ZoneId"] = 256;
            Assert.Throws<ArgumentException>(() => copy.Forms["Entry"].CreateFormPreview("Samples", row, culture, Clock));
            row["ZoneId"] = null;
            row["ShiftId"] = -32769;
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Samples", new[] { row }, culture, Clock).ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void NumericReportControlsBindAndSummarizeReopenedCurrencyRows(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = model.Tables.Add("Adjustments");
            table.Columns.Add("Amount", AccessDataType.Currency);
            table.Columns.Add("Posted", AccessDataType.DateTime);
            using var app = model.BuildApplication();
            AccessDesign Layout() => new AccessDesign("Totals", 7200, 420).Bind(app.Tables["Adjustments"]);
            var invalid = Layout().CalculatedTextBox("Bad", AccessExpression.Parse("=Int([Posted])"), 0, 0, 2000, 360);
            Assert.Throws<NotSupportedException>(() => app.Reports.Add("Invalid", invalid));
            app.Reports.Add("Listing", Layout().ReportSections(420, 420)
                .CalculatedTextBox("Whole", AccessExpression.Parse("=Fix([Amount])"), 0, 0, 2000, 360)
                .CalculatedTextBox("Gross", AccessExpression.Parse("=Sum(Abs([Amount]))"), 0, 0, 2000, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Direction", AccessExpression.Parse("=Sum(Sgn(Int([Amount])))"), 2200, 0, 2000, 360, AccessSection.ReportFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var rows = new[] { new AccessRowValues { ["Amount"] = -0.75m }, new AccessRowValues { ["Amount"] = 2.5m } };
            var sections = copy.Reports["Listing"].PrepareReport().Evaluate("Adjustments", rows, CultureInfo.InvariantCulture, Clock).ToArray();
            Assert.Equal(new object?[] { 0m, 2m }, sections.Where(s => s.Section == AccessSection.Detail).Select(s => s.Values["Whole"]));
            var footer = sections.Single(s => s.Section == AccessSection.ReportFooter);
            Assert.Equal(3.25d, footer.Values["Gross"]);
            Assert.Equal(0d, footer.Values["Direction"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DatePartsBindToDateFieldsAndSummarizeReopenedReportRows(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = model.Tables.Add("Samples");
            table.Columns.Add("RecordedAt", AccessDataType.DateTime);
            table.Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            AccessDesign Layout() => new AccessDesign("Readings", 7200, 420).Bind(app.Tables["Samples"])
                .TextBox("Quantity", app.Tables["Samples"].Columns["Units"], 0, 0, 2400, 360)
                .ReportSections(420, 420);
            foreach (string invalid in new[] { "=Sum(Year([Units]))", "=Sum(Year([RecordedAt])+[RecordedAt])" }) {
                var layout = Layout().CalculatedTextBox("Result", AccessExpression.Parse(invalid),
                    0, 0, 2400, 360, AccessSection.ReportFooter);
                Assert.Throws<NotSupportedException>(() => app.Reports.Add("Invalid", layout));
            }
            app.Reports.Add("Listing", Layout()
                .CalculatedTextBox("Minutes", AccessExpression.Parse("=Sum(Hour([RecordedAt])*60+Minute([RecordedAt]))"),
                    0, 0, 2400, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Weighted", AccessExpression.Parse("=Sum(Day([RecordedAt])*[Units])"),
                    2600, 0, 2400, 360, AccessSection.ReportFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var rows = new[] {
                new AccessRowValues { ["RecordedAt"] = new DateTime(2024, 2, 29, 13, 30, 45), ["Units"] = 2 },
                new AccessRowValues { ["RecordedAt"] = null, ["Units"] = 100 },
                new AccessRowValues { ["RecordedAt"] = new DateTime(2024, 3, 1, 0, 5, 0), ["Units"] = 3 }
            };
            var footer = copy.Reports["Listing"].PrepareReport().Evaluate("Samples", rows, CultureInfo.InvariantCulture, Clock)
                .Single(section => section.Section == AccessSection.ReportFooter);
            Assert.Equal(815d, footer.Values["Minutes"]);
            Assert.Equal(61d, footer.Values["Weighted"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void CalendarAggregatesBindBothDatesAndRetainWeekRulesOnReopen(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = model.Tables.Add("Trips");
            table.Columns.Add("Departure", AccessDataType.DateTime);
            table.Columns.Add("Arrival", AccessDataType.DateTime);
            table.Columns.Add("Seats", AccessDataType.Int32);
            using var app = model.BuildApplication();
            AccessDesign Layout() => new AccessDesign("Durations", 7200, 420).Bind(app.Tables["Trips"])
                .TextBox("Capacity", app.Tables["Trips"].Columns["Seats"], 0, 0, 2200, 360)
                .ReportSections(420, 420);
            var invalid = Layout().CalculatedTextBox("Duration", AccessExpression.Parse("=Sum(DateDiff(\"n\",[Departure],[Seats]))"),
                0, 0, 2200, 360, AccessSection.ReportFooter);
            Assert.Throws<NotSupportedException>(() => app.Reports.Add("Invalid", invalid));
            app.Reports.Add("Schedule", Layout()
                .CalculatedTextBox("Minutes", AccessExpression.Parse("=Sum(DateDiff(\"n\",[Departure],[Arrival]))"),
                    0, 0, 2200, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("WeekNumber", AccessExpression.Parse("=Max(DatePart(\"ww\",[Arrival],2,2))"),
                    2400, 0, 2200, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Departures", AccessExpression.Parse("=Sum(Weekday([Departure],2))"),
                    4800, 0, 2200, 360, AccessSection.ReportFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var rows = new[] {
                new AccessRowValues { ["Departure"] = new DateTime(2020, 12, 31, 23, 59, 59), ["Arrival"] = new DateTime(2021, 1, 1), ["Seats"] = 2 },
                new AccessRowValues { ["Departure"] = new DateTime(2021, 1, 3), ["Arrival"] = null, ["Seats"] = 1 },
                new AccessRowValues { ["Departure"] = null, ["Arrival"] = new DateTime(2021, 1, 4), ["Seats"] = 3 }
            };
            var footer = copy.Reports["Schedule"].PrepareReport().Evaluate("Trips", rows, CultureInfo.InvariantCulture, Clock)
                .Single(section => section.Section == AccessSection.ReportFooter);
            Assert.Equal(1d, footer.Values["Minutes"]);
            Assert.Equal(53, footer.Values["WeekNumber"]);
            Assert.Equal(11d, footer.Values["Departures"]);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ShortTextCalculationsSurviveNativeFormAndReportStorage(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Samples").Columns.Add("Title", AccessDataType.ShortText, 80);
            using var app = model.BuildApplication();
            var layout = new AccessDesign("Readings", 7200, 420).Bind(app.Tables["Samples"])
                .CalculatedTextBox("Prefix", AccessExpression.Parse("=UCase(Left(Trim([Title]),3))"), 0, 0, 2400, 360)
                .CalculatedTextBox("Suffix", AccessExpression.Parse("=IIf(IsNull([Title]),\"missing\",Mid([Title],2))"), 2600, 0, 3600, 360);
            app.Forms.Add("Entry", layout);
            app.Reports.Add("Listing", layout.ReportSections(420, 420)
                .CalculatedTextBox("Letters", AccessExpression.Parse("=Sum(Len(Mid(Trim([Title]),2,3)))"), 0, 0, 2400, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Ending", AccessExpression.Parse("=Max(Right([Title],2))"), 2600, 0, 2400, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Initial", AccessExpression.Parse("=First(UCase(Left(Trim([Title]),1)))"), 5200, 0, 1200, 360, AccessSection.ReportFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var row = new AccessRowValues { ["Title"] = " paper" };
            var culture = CultureInfo.InvariantCulture;
            var sections = copy.Reports["Listing"].PrepareReport()
                .Evaluate("Samples", new[] { row, new AccessRowValues { ["Title"] = null } }, culture, Clock).ToArray();
            var footer = sections.Single(section => section.Section == AccessSection.ReportFooter).Values;
            Assert.Equal(3d, footer["Letters"]);
            Assert.Equal("er", footer["Ending"]);
            Assert.Equal("P", footer["Initial"]);
            var localized = copy.Reports["Listing"].PrepareReport().Evaluate("Samples",
                new[] { new AccessRowValues { ["Title"] = " izmir" } }, CultureInfo.GetCultureInfo("tr-TR"), Clock);
            Assert.Equal("İ", localized.Single(s => s.Section == AccessSection.ReportFooter).Values["Initial"]);
            var details = sections.Where(section => section.Section == AccessSection.Detail).ToArray();
            Assert.Equal("PAP", details[0].Values["Prefix"]);
            Assert.Equal("paper", details[0].Values["Suffix"]);
            Assert.Null(details[1].Values["Prefix"]);
            Assert.Equal("missing", details[1].Values["Suffix"]);
            var preview = copy.Forms["Entry"].CreateFormPreview("Samples", row, culture, Clock);
            Assert.Contains(">PAP</text>", OfficeDrawingSvgExporter.ToSvg(preview));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void SingleBindingsKeepTheirTypeThroughNativeReportsAndFormPreviews(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Samples").Columns.Add("Reading", AccessDataType.Single);
            using var app = model.BuildApplication();
            var field = app.Tables["Samples"].Columns["Reading"];
            var layout = new AccessDesign("Readings", 7200, 420)
                .TextBox("Measured", field, 0, 0, 2400, 360)
                .CalculatedTextBox("Scaled", AccessExpression.Parse("=[Reading]*3"), 2600, 0, 3600, 360);
            app.Forms.Add("Entry", layout);
            app.Reports.Add("Listing", layout.ReportSections(420, 420)
                .CalculatedTextBox("Least", AccessExpression.Parse("=Min([Reading])"), 0, 0, 2400, 360, AccessSection.ReportFooter)
                .CalculatedTextBox("Spread", AccessExpression.Parse("=StDevP([Reading])"), 2600, 0, 3600, 360, AccessSection.ReportFooter));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var plan = copy.Reports["Listing"].PrepareReport();
            var row = new AccessRowValues { ["Reading"] = 3.8f };
            var culture = CultureInfo.InvariantCulture;
            var sections = plan.Evaluate("Samples", new[] { row }, culture, Clock).ToArray();
            var detail = sections.Single(s => s.Section == AccessSection.Detail).Values;
            Assert.Equal(3.8f, Assert.IsType<float>(detail["Measured"]));
            Assert.Equal((double)3.8f * 3, Assert.IsType<double>(detail["Scaled"]));
            var totals = sections.Single(s => s.Section == AccessSection.ReportFooter).Values;
            Assert.Equal(3.8f, Assert.IsType<float>(totals["Least"]));
            Assert.Equal(0.0002392079874463053d, Assert.IsType<double>(totals["Spread"]));
            var preview = copy.Forms["Entry"].CreateFormPreview("Samples", row, culture, Clock);
            Assert.Contains(">3.8</text>", OfficeDrawingSvgExporter.ToSvg(preview));
            row["Reading"] = 3.8d;
            Assert.Throws<ArgumentException>(() => plan.Evaluate("Samples", new[] { row }, culture, Clock).ToArray());
            row["Reading"] = float.PositiveInfinity;
            Assert.Throws<OverflowException>(() => copy.Forms["Entry"].CreateFormPreview("Samples", row, culture, Clock));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DirectDateAndCurrencyBindingsFormatOnlyWhenDrawing(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = schema.Tables.Add("Items");
            table.Columns.Add("RecordedAt", AccessDataType.DateTime);
            table.Columns.Add("Cost", AccessDataType.Currency);
            using var app = schema.BuildApplication();
            var fields = app.Tables["Items"].Columns;
            var layout = new AccessDesign("Items", 7200, 480)
                .TextBox("Recorded", fields["RecordedAt"], 60, 30, 3600, 360)
                .TextBox("Amount", fields["Cost"], 3900, 30, 2900, 360);
            var form = app.Forms.Add("Inventory", layout);
            form.BindTextBox("Recorded", fields["Cost"]);
            form.BindTextBox("Recorded", fields["RecordedAt"]);
            var report = app.Reports.Add("Listing", layout);
            report.BindTextBox("Amount", fields["RecordedAt"]);
            report.BindTextBox("Amount", fields["Cost"]);
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var plan = copy.Reports["Listing"].PrepareReport();
            var paper = new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360);
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.CurrencySymbol = "USD";
            culture.NumberFormat.CurrencyDecimalDigits = 2;
            culture.DateTimeFormat.ShortDatePattern = "dd.MM.yyyy";
            culture.DateTimeFormat.LongTimePattern = "HH:mm:ss";
            var timestamp = new DateTime(2024, 2, 29, 13, 30, 45);
            var row = new AccessRowValues { ["RecordedAt"] = timestamp, ["Cost"] = 1.1234m };
            var values = Assert.Single(plan.Evaluate("Items", new[] { row }, culture, Clock)).Values;
            Assert.Equal(timestamp, values["Recorded"]);
            Assert.Equal(1.1234m, values["Amount"]);
            static string[] Text(OfficeDrawing drawing) => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            void Check(params string[] expected) {
                Assert.Equal(expected, Text(copy.Forms["Inventory"].CreateFormPreview("Items", row, culture, Clock)));
                var page = Assert.Single(plan.Paginate("Items", new[] { row }, culture, Clock, paper));
                Assert.Equal(expected, Text(page.CreateDrawing()));
            }
            Check("29.02.2024 13:30:45", "USD1.12");
            var drawing = Assert.Single(plan.Paginate("Items", new[] { row }, culture, Clock, paper)).CreateDrawing();
            var labels = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).ToArray();
            Assert.Equal("end", (string?)labels[1].Attribute("text-anchor"));
            Assert.Equal(139.25, (double)labels[1].Attribute("x")!, 2); // 145 pt wide, including native Currency padding
            row["RecordedAt"] = timestamp.Date;
            row["Cost"] = null;
            Check("29.02.2024");
            row["RecordedAt"] = new DateTime(1899, 12, 30, 13, 30, 45);
            Check("13:30:45");
            row["RecordedAt"] = null;
            Check();
            row["Cost"] = 1.12345m;
            Assert.Throws<OverflowException>(() => Check());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void FixedSectionsUseSelectedRecordAndTotalsAcrossSuppliedRows(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var units = app.Tables["Items"].Columns["Units"];
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 3000, 720)
                .FormSections(480, 540)
                .TextBox("Selected", units, 120, 60, 1200, 360, AccessSection.FormHeader)
                .TextBox("Total", units, 1500, 60, 1200, 360, AccessSection.FormHeader)
                .TextBox("Quantity", units, 120, 60, 1200, 360)
                .TextBox("DoubleUnits", units, 120, 60, 1200, 360, AccessSection.FormFooter));
            form.SetTextBoxExpression("Total", AccessExpression.Parse("=Sum([Units])"));
            form.SetTextBoxExpression("DoubleUnits", AccessExpression.Parse("=[Units]*2"));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var saved = reopened.Forms["Inventory"];
            var rows = new[] { new AccessRowValues { ["Units"] = 4 }, new AccessRowValues { ["Units"] = 8 },
                new AccessRowValues { ["Units"] = null } };
            static string[] Values(OfficeDrawing drawing) => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing))
                .Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            var culture = CultureInfo.InvariantCulture;
            Assert.Equal(new[] { "4", "12", "4", "8", "8" }, Values(saved.CreateContinuousFormPreview("Items", rows, culture, Clock)));
            Assert.Equal(new[] { "8", "12", "4", "8", "16" }, Values(saved.CreateContinuousFormPreview("Items", rows, culture, Clock, 1)));
            Assert.Equal(new[] { "12", "4", "8" }, Values(saved.CreateContinuousFormPreview("Items", rows, culture, Clock, 2)));
            Assert.Equal(new[] { "8", "8", "8", "16" }, Values(saved.CreateFormPreview("Items", rows[1], culture, Clock)));
            Assert.Throws<ArgumentOutOfRangeException>(() => saved.CreateContinuousFormPreview("Items", rows, culture, Clock, -1));
            Assert.Throws<ArgumentOutOfRangeException>(() => saved.CreateContinuousFormPreview("Items", rows, culture, Clock, rows.Length));
        }


        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void FormSectionsSurroundAllRowsAndProtectFooterEvents(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var units = app.Tables["Items"].Columns["Units"];
            var layout = new AccessDesign("Items", 2400, 720)
                .TextBox("CountText", units, 120, 60, 1200, 360)
                .FormSections(480, 540)
                .Button("Done", "Close", 240, 60, 1200, 360, AccessSection.FormFooter)
                .Label("Title", "Stock", 120, 60, 1200, 360, AccessSection.FormHeader);
            Assert.Throws<ArgumentException>(() => app.Reports.Add("Invalid", layout));
            var form = app.Forms.Add("Inventory", layout);
            form.SetSectionHeight(AccessSection.FormHeader, 600);
            form.SetControlBounds("Done", 240, 90, 1500, 360);
            Assert.Throws<ArgumentOutOfRangeException>(() => form.SetSectionHeight(AccessSection.FormFooter, 440));
            var rows = new[] { new AccessRowValues { ["Units"] = 4 }, new AccessRowValues { ["Units"] = 8 } };
            var list = form.CreateContinuousFormPreview("Items", rows, CultureInfo.InvariantCulture, Clock);
            Assert.Equal(129, list.Height);
            Assert.Equal(new[] { 3d, 33d, 69d, 106.5d }, list.Elements.OfType<OfficeDrawingGroup>().Select(g => g.Y));
            XNamespace ns = "http://www.w3.org/2000/svg";
            Assert.Equal(new[] { "Stock", "4", "8", "Close" },
                XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(list)).Descendants(ns + "text").Select(t => t.Value));
            Assert.Equal(93, form.CreateFormPreview("Items", rows[0], CultureInfo.InvariantCulture, Clock).Height);
            app.Macros.Add("Halt", AccessMacroAction.StopMacro);
            form.SetEventBinding(AccessEventKind.Click, "Halt", "Done");
            form.EditLayout(d => d.Label("Extra", "More", 1450, 60, 900, 360, AccessSection.FormHeader));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var saved = reopened.Forms["Inventory"];
            Assert.Throws<NotSupportedException>(() => saved.EditLayout(d => d.RemoveFormSections()));
            var footer = saved.Definition!.Children.Single(c => c.Name == "FormFooter");
            Assert.Equal("Halt", Assert.Single(Assert.Single(footer.Children).EventBindings).Expression);
            saved.SetEventBinding(AccessEventKind.Click, null, "Done");
            saved.EditLayout(d => d.RemoveFormSections());
            Assert.Equal("Detail", Assert.Single(saved.Definition!.Children).Name);
            Assert.Equal(72, saved.CreateContinuousFormPreview("Items", rows, CultureInfo.InvariantCulture, Clock).Height);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ContinuousFormsRepeatOrderedRecordsAndCanSwitchToSingleView(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var units = schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            schema.Queries.Add("Listing", new AccessSelect(units));
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Items", 2400, 721).Bind(app.Queries["Listing"])
                .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), 120, 60, 1200, 360);
            var form = app.Forms.Add("Inventory", design);
            Assert.Equal(AccessFormView.Continuous, form.DefaultView);
            var rows = new[] { new AccessRowValues { ["Units"] = 6 }, new AccessRowValues { ["Units"] = 2 } };
            var drawing = form.CreateContinuousFormPreview("Listing", rows, CultureInfo.InvariantCulture, Clock);
            Assert.Equal(72.1, drawing.Height);
            var frames = drawing.Elements.OfType<OfficeDrawingGroup>().ToArray();
            Assert.Equal(new[] { 3d, 39.05d }, frames.Select(f => f.Y));
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
            XNamespace ns = "http://www.w3.org/2000/svg";
            Assert.Equal(new[] { "12", "4" }, svg.Descendants(ns + "text").Select(t => t.Value));
            Assert.Throws<ArgumentException>(() => form.CreateContinuousFormPreview("Items", rows, CultureInfo.InvariantCulture, Clock));
            Assert.Throws<ArgumentOutOfRangeException>(() => form.CreateContinuousFormPreview("Listing",
                Array.Empty<AccessRowValues>(), CultureInfo.InvariantCulture, Clock));
            Assert.Throws<ArgumentOutOfRangeException>(() => form.CreateContinuousFormPreview("Listing",
                Enumerable.Repeat(rows[0], 1001).ToArray(), CultureInfo.InvariantCulture, Clock));
            Assert.Throws<OperationCanceledException>(() => form.CreateContinuousFormPreview("Listing", rows,
                CultureInfo.InvariantCulture, Clock, cancellationToken: new CancellationToken(true)));
            rows[1]["Units"] = "two";
            Assert.Throws<ArgumentException>(() => form.CreateContinuousFormPreview("Listing", rows, CultureInfo.InvariantCulture, Clock));
            form.EditLayout(d => d.FormView(AccessFormView.Single));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var single = reopened.Forms["Inventory"];
            Assert.Equal(AccessFormView.Single, single.DefaultView);
            Assert.Throws<InvalidOperationException>(() => single.CreateContinuousFormPreview("Listing", rows, CultureInfo.InvariantCulture, Clock));
            Assert.Equal(36.05, single.CreateFormPreview("Listing", rows[0], CultureInfo.InvariantCulture, Clock).Height);
            single.SetSectionHeight(AccessSection.Detail, 900);
            single.SetWidth(2500);
            Assert.Equal(45, single.CreateFormPreview("Listing", rows[0], CultureInfo.InvariantCulture, Clock).Height);
            single.EditLayout(d => d.FormView(AccessFormView.Continuous));
            Assert.Equal(AccessFormView.Continuous, single.DefaultView);
            Assert.Throws<ArgumentException>(() => app.Reports.Add("Invalid", design.FormView(AccessFormView.Single)));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void TwoStateCheckBoxesPreserveBooleanValuesAndRenderOnlyTheSuppliedState(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = schema.Tables.Add("Items");
            var flag = items.Columns.Add("InStock", AccessDataType.Boolean);
            items.Columns.Add("Quantity", AccessDataType.Int32);
            schema.Queries.Add("Inventory", new AccessSelect(flag));
            using var app = schema.BuildApplication();
            var fields = app.Tables["Items"].Columns;
            var layout = new AccessDesign("Items", 2400, 900);
            Assert.Throws<ArgumentException>(() => layout.CheckBox("Available", fields["Quantity"], 120, 60, 300, 300));
            layout.CheckBox("Available", fields["InStock"], 120, 60, 300, 300);
            var form = app.Forms.Add("Stock", layout);
            form.SetControlBounds("Available", 180, 90, 360, 360);
            app.Reports.Add("Listing", layout.Bind(app.Queries["Inventory"]));
            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var preview = loaded.Forms["Stock"];
            var plan = loaded.Reports["Listing"].PrepareReport();
            Assert.Equal(AccessDataType.Boolean, plan.RequiredFields["InStock"]);
            var row = new AccessRowValues { ["InStock"] = true };
            XDocument Draw() => XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(
                preview.CreateFormPreview("Items", row, CultureInfo.InvariantCulture, Clock)));
            object? Read() => Assert.Single(plan.Evaluate("Inventory", new[] { row }, CultureInfo.InvariantCulture, Clock)).Values["Available"];
            XNamespace ns = "http://www.w3.org/2000/svg";
            var selected = Draw();
            Assert.True(Assert.IsType<bool>(Read()));
            row["InStock"] = false;
            var clear = Draw();
            Assert.False(Assert.IsType<bool>(Read()));
            Assert.Empty(selected.Descendants(ns + "text"));
            Assert.Equal(clear.Descendants(ns + "path").Count() + 1, selected.Descendants(ns + "path").Count());
            row["InStock"] = -1;
            Assert.Throws<ArgumentException>(() => Draw());
            row["InStock"] = null;
            Assert.Throws<ArgumentException>(() => Read());

            loaded.Macros.Add("Halt", AccessMacroAction.StopMacro);
            preview.SetEventBinding(AccessEventKind.AfterUpdate, "Halt", "Available");
            preview.SetEventBinding(AccessEventKind.Click, "Halt", "Available");
            Assert.Throws<NotSupportedException>(() => preview.EditLayout(d => d.RemoveControl("Available")));
            preview.EditLayout(d => d.Label("Title", "In stock", 600, 90, 1500, 360));
            var check = preview.Definition!.Children.Single().Children.Single(c => c.Name == "Available");
            Assert.Equal(180, check.Left);
            Assert.Equal("Halt", check.EventBindings.Single(b => b.Name == "AfterUpdate").Expression);
            Assert.Equal("Halt", check.EventBindings.Single(b => b.Name == "Click").Expression);
            row["InStock"] = true;
            Assert.Throws<NotSupportedException>(() => Draw());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void PreviewClipsTextToNativeBoundsAndUsesOnlyTheSuppliedRow(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = schema.Tables.Add("Items");
            items.Columns.Add("Item", AccessDataType.ShortText);
            items.Columns.Add("Units", AccessDataType.Int32);
            items.AppendRow(new AccessRowValues { ["Item"] = "Stored", ["Units"] = 77 });
            using var application = schema.BuildApplication();
            application.Forms.Add("Stock", new AccessDesign("Items", 7200, 1440)
                .Label("Title", "Item", 120, 60, 1200, 400)
                .TextBox("Product", application.Tables["Items"].Columns["Item"], 1500, 60, 3200, 400)
                .CalculatedTextBox("DoubleUnits", AccessExpression.Parse("=[Units]*2"), 4800, 60, 1800, 400)
                .Button("Done", "Done", 5400, 840, 1800, 600));
            using var stream = new MemoryStream();
            application.Save(stream);
            stream.Position = 0;
            using var loaded = AccessDocument.Load(stream);
            var form = loaded.Forms["Stock"];
            var row = new AccessRowValues { ["Item"] = "Łódź & <papier>", ["units"] = 12 };
            Assert.True(loaded.Capabilities.Single(c => c.Operation == "form.preview").IsSupported);
            var drawing = form.CreateFormPreview("items", row, CultureInfo.InvariantCulture, Clock);
            Assert.Equal(360, drawing.Width);
            Assert.Equal(72, drawing.Height);
            var clips = drawing.Elements.OfType<OfficeDrawingGroup>().ToArray();
            Assert.Equal(4, clips.Length);
            Assert.Equal(75, clips[1].X);
            Assert.Equal(3, clips[1].Y);
            Assert.Equal(160, clips[1].ClipPath.Width);
            Assert.Equal(20, clips[1].ClipPath.Height);
            row["Item"] = null;
            var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));
            XNamespace ns = "http://www.w3.org/2000/svg";
            Assert.Equal(new[] { "Item", "Łódź & <papier>", "24", "Done" }, svg.Descendants(ns + "text").Select(t => t.Value));
            Assert.Equal(3, form.CreateFormPreview("Items", row, CultureInfo.InvariantCulture, Clock)
                .Elements.OfType<OfficeDrawingGroup>().Count());
            Assert.Throws<InvalidOperationException>(() => form.CreateFormPreview());
            Assert.Throws<ArgumentException>(() => form.CreateFormPreview("Other", row, CultureInfo.InvariantCulture, Clock));
            row.Remove("Units");
            Assert.Throws<KeyNotFoundException>(() => form.CreateFormPreview("Items", row, CultureInfo.InvariantCulture, Clock));
            Assert.False(loaded.IsModified);
        }

        [Fact]
        public void ContinuousPreviewAppliesControlAndTextLimitsAcrossTheWholeDrawing() {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText, 255);
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Items", 2400, 4800);
            for (int i = 0; i < 11; i++)
                design.TextBox("Text" + i, app.Tables["Items"].Columns["Item"], 120, i * 400, 1800, 360);
            var form = app.Forms.Add("Inventory", design);
            var row = new AccessRowValues { ["Item"] = new string('A', 255) };
            Assert.Throws<ArgumentOutOfRangeException>(() => form.CreateContinuousFormPreview("Items",
                Enumerable.Repeat(row, 910).ToArray(), CultureInfo.InvariantCulture, Clock));
            Assert.Throws<InvalidOperationException>(() => form.CreateContinuousFormPreview("Items",
                Enumerable.Repeat(row, 357).ToArray(), CultureInfo.InvariantCulture, Clock));
        }

        [Fact]
        public void UnboundPreviewRequiresAnInertFormAndHonorsCancellation() {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var design = new AccessDesign("Menu").Button("CloseMenu", "Close", 0, 0, 1500, 400);
            var form = app.Forms.Add("Menu", design);
            Assert.Contains("Close", OfficeDrawingSvgExporter.ToSvg(form.CreateFormPreview()));
            Assert.Throws<OperationCanceledException>(() => form.CreateFormPreview(cancellationToken: new CancellationToken(true)));
            var report = app.Reports.Add("Summary", new AccessDesign("Items"));
            Assert.Throws<InvalidOperationException>(() => report.CreateFormPreview());
            app.Macros.Add("Halt", AccessMacroAction.StopMacro);
            form.SetEventBinding(AccessEventKind.Click, "Halt", "CloseMenu");
            Assert.False(app.Capabilities.Single(c => c.Operation == "form.preview").IsSupported);
            Assert.Throws<NotSupportedException>(() => form.CreateFormPreview());
        }
    }
}

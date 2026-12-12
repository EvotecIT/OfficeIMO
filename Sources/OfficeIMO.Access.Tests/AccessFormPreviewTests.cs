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

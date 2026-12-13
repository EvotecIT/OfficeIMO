namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessVbaHostAuthoringTests {
        private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", name);
        private static byte[] Save(AccessDocument document) { using MemoryStream bytes = new MemoryStream(); document.Save(bytes); return bytes.ToArray(); }
        private static IEnumerable<AccessDesignerNode> Nodes(AccessDesignerNode node) => new[] { node }.Concat(node.Children.SelectMany(Nodes));

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AssigningMissingTabIndexesLeavesTheFormPreviewUnchanged(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var field = app.Tables["Items"].Columns["Item"];
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 5600, 1200)
                .TextBox("Product", field, 100, 100, 1200, 360)
                .CalculatedTextBox("LengthBox", AccessExpression.Parse("=Len([Item])"), 1500, 100, 1200, 360));
            string Preview() => OfficeIMO.Drawing.OfficeDrawingSvgExporter.ToSvg(form.CreateFormPreview("Items",
                new AccessRowValues { ["Item"] = "Pear" }, System.Globalization.CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)));
            Assert.Throws<NotSupportedException>(() => form.GetTabOrder());
            var before = Preview();
            Assert.Contains("Pear", before);
            form.EditLayout(l => l.TabOrder("LengthBox", "Product"));
            Assert.Equal(new[] { "LengthBox", "Product" }, form.GetTabOrder());
            Assert.Equal(before, Preview());
            form.EditLayout(l => l.RemoveControl("LengthBox"));
            Assert.Equal("Product", Assert.Single(form.GetTabOrder()));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void MixedControlTabOrdersRemainLocalToEachFormSection(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = schema.Tables.Add("Items").Columns;
            fields.Add("Item", AccessDataType.ShortText);
            fields.Add("Ready", AccessDataType.Boolean);
            using var app = schema.BuildApplication();
            fields = app.Tables["Items"].Columns;
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 5600, 900).FormSections(600, 600)
                .Button("Back", "Back", 100, 100, 1200, 360, AccessSection.FormHeader)
                .Button("NextItem", "Next", 1500, 100, 1200, 360, AccessSection.FormHeader)
                .TextBox("Product", fields["Item"], 100, 100, 1200, 360)
                .CheckBox("Available", fields["Ready"], 1500, 100, 360, 360)
                .Button("Done", "OK", 2400, 100, 1200, 360)
                .TextBox("CurrentItem", fields["Item"], 100, 100, 1200, 360, AccessSection.FormFooter)
                .Button("CloseForm", "Close", 1500, 100, 1200, 360, AccessSection.FormFooter)
                .TabOrder(AccessSection.FormHeader, "NextItem", "Back")
                .TabOrder("Product", "Done", "Available")
                .TabOrder(AccessSection.FormFooter, "CloseForm", "CurrentItem"));
            form.CodeBehind("Private Sub Done_Click()\r\nEnd Sub\r\nPrivate Sub Available_Click()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Done");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Available");
            var before = Save(app);
            Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.TabOrder(AccessSection.FormFooter, "Done", "CurrentItem")));
            Assert.Throws<ArgumentOutOfRangeException>(() => form.GetTabOrder(AccessSection.PageHeader));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.RemoveControl("Available")));
            Assert.Equal(before, Save(app));
            form.SetControlBounds("Available", 1560, 120, 400, 400);
            form.SetControlBounds("Back", 120, 110, 1250, 380);
            form.SetControlBounds("CurrentItem", 120, 100, 1250, 360);
            form.SetSectionHeight(AccessSection.Detail, 620);
            form.SetWidth(5100);
            var resized = Save(app);
            Assert.Throws<ArgumentOutOfRangeException>(() => form.SetSectionHeight(AccessSection.Detail, 519));
            Assert.Throws<ArgumentOutOfRangeException>(() => form.SetWidth(3599));
            Assert.Equal(resized, Save(app));
            form.EditLayout(l => l.TabOrder("Available", "Product", "Done")
                .TabOrder(AccessSection.FormHeader, "Back", "NextItem"));
            using var copy = AccessDocument.Load(new MemoryStream(Save(app)));
            var saved = copy.Forms["Inventory"];
            Assert.Equal(5100, saved.Definition!.Width);
            Assert.Equal(620, saved.Definition.Children.Single(n => n.NativeKind == 152).Height);
            Assert.Equal(1560, Nodes(saved.Definition).Single(n => n.Name == "Available").Left);
            Assert.Equal(380, Nodes(saved.Definition).Single(n => n.Name == "Back").Height);
            Assert.Equal(1250, Nodes(saved.Definition).Single(n => n.Name == "CurrentItem").Width);
            Assert.Equal(new[] { "Back", "NextItem" }, saved.GetTabOrder(AccessSection.FormHeader));
            Assert.Equal(new[] { "Available", "Product", "Done" }, saved.GetTabOrder());
            Assert.Equal(new[] { "CloseForm", "CurrentItem" }, saved.GetTabOrder(AccessSection.FormFooter));
            foreach (var name in new[] { "Done", "Available" })
                Assert.Equal(AccessEventKind.Click, Assert.Single(Nodes(saved.Definition!).Single(n => n.Name == name).EventBindings).Kind);
            saved.EditLayout(l => l.RemoveFormSections().Button("NewButton", "New", 3800, 100, 1200, 360));
            Assert.Throws<NotSupportedException>(() => saved.GetTabOrder(AccessSection.FormFooter));
            Assert.Equal(new[] { "Available", "Product", "Done", "NewButton" }, saved.GetTabOrder());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void SimpleTextBoxTabOrderSurvivesClassEditsAndInputChanges(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var field = app.Tables["Items"].Columns["Item"];
            var design = new AccessDesign("Items", 5600, 1200)
                .Label("Title", "Products", 100, 100, 1200, 360)
                .TextBox("Product", field, 1500, 100, 1200, 360)
                .TextBox("Extra", field, 2900, 100, 1200, 360)
                .CalculatedTextBox("LengthBox", AccessExpression.Parse("=Len([Item])"), 4300, 100, 1200, 360)
                .TabOrder("extra", "LengthBox", "Product");
            Assert.Throws<NotSupportedException>(() => app.Reports.Add("Invalid", design));
            var form = app.Forms.Add("Inventory", design);
            Assert.Equal(new[] { "Extra", "LengthBox", "Product" }, form.GetTabOrder());
            form.CodeBehind("Private Sub Product_Change()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Change, "[Event Procedure]", "Product");
            var source = app.GetVbaProject().GetModule("Form_Inventory").Source;
            var original = Save(app);
            using (app.BeginUpdate()) form.EditLayout(l => l.TabOrder("Product", "LengthBox", "Extra"));
            Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.TabOrder("Extra", "Extra", "Product")));
            Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.TabOrder("Extra", "Product")));
            Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.TabOrder(AccessSection.FormFooter, "Product")));
            Assert.Equal(original, Save(app));
            form.EditLayout(l => l.RemoveControl("Extra").TextBox("NewBox", field, 100, 650, 1200, 360));
            Assert.Equal(new[] { "LengthBox", "Product", "NewBox" }, form.GetTabOrder());
            form.EditLayout(l => l.TabOrder("Product", "NewBox", "LengthBox"));
            using var copy = AccessDocument.Load(new MemoryStream(Save(app)));
            var saved = copy.Forms["Inventory"];
            Assert.Equal(new[] { "Product", "NewBox", "LengthBox" }, saved.GetTabOrder());
            Assert.Equal(new[] { "Title", "Product", "LengthBox", "NewBox" },
                saved.Definition!.Children.Single(n => n.Name == "Detail").Children.Select(c => c.Name));
            Assert.Equal(source, copy.GetVbaProject().GetModule("Form_Inventory").Source);
            var product = Nodes(saved.Definition!).Single(n => n.Name == "Product");
            Assert.Equal(AccessEventKind.Change, Assert.Single(product.EventBindings).Kind);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void EditLayoutWithBoundClickStubsPreservesClassesAndRejectsUnresolvedCode(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items")
                .Button("Done", "Close", 100, 100, 1200, 360)
                .Label("Title", "Products", 1500, 100, 1200, 360));
            var report = app.Reports.Add("Summary", new AccessDesign("Summary")
                .Label("Header", "Products", 100, 100, 1200, 360));
            form.CodeBehind("Private Sub Done_Click()\r\n    ' Retain me\r\nEnd Sub\r\n");
            report.CodeBehind("Private Sub Header_Click()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Done");
            void AddNote(AccessDesign design) => design.Label("Note", "Status", 100, 650, 1400, 320);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(AddNote));
            report.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Header");
            var before = Save(app);
            using (app.BeginUpdate()) {
                form.EditLayout(AddNote);
                Assert.Contains(Nodes(form.Definition!), n => n.Name == "Note");
            }
            Assert.Equal(before, Save(app));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveControl("Done")));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveControl("Done")
                .Button("Done", "Replacement", 100, 100, 1200, 360)));
            using (app.BeginUpdate()) {
                form.EditLayout(d => d.FormView(AccessFormView.Single));
                Assert.Equal(AccessFormView.Single, form.DefaultView);
            }
            Assert.Equal(AccessFormView.Continuous, form.DefaultView);
            using (app.BeginUpdate()) {
                report.EditLayout(d => d.Bind(app.Tables["Items"]));
                Assert.Equal("Items", report.Definition!.RecordSource);
                report.EditLayout(d => d.Unbind());
                Assert.Null(report.Definition!.RecordSource);
                Assert.DoesNotContain(app.Dependencies, d => d.SourceObjectId == report.Id && d.Kind == "record-source");
            }
            Assert.Equal(before, Save(app));
            var streams = app.ApplicationStreams.Where(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase))
                .ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.NotEmpty(streams);
            form.EditLayout(d => d.RemoveControl("Title").FormSections(420, 420)
                .Label("Note", "Status", 100, 20, 1400, 320, AccessSection.FormHeader)
                .Button("Confirm", "Confirm", 100, 20, 1400, 320, AccessSection.FormFooter));
            report.EditLayout(d => d.PageSections(420, 420).ReportSections(420, 420)
                .Label("Note", "Status", 100, 20, 1400, 320, AccessSection.ReportHeader)
                .Label("Discard", "Temporary", 100, 20, 1400, 320, AccessSection.PageFooter));
            report.EditLayout(d => d.RemovePageSections());
            using (var edited = AccessDocument.Load(new MemoryStream(Save(app)))) {
                foreach (var stream in streams)
                    Assert.Equal(stream.Value, edited.ApplicationStreams.Single(s => s.Path == stream.Key).Payload.GetBytes());
            }
            form.CodeBehind("Private Sub Done_Click()\r\n    ' Retain me\r\nEnd Sub\r\nPrivate Sub Confirm_Click()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Confirm");
            var withFooter = Save(app);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveFormSections()));
            Assert.Equal(withFooter, Save(app));
            var original = app.GetVbaProject();
            form.EditLayout(d => d.Label("EndNote", "End", 1800, 20, 1200, 320, AccessSection.FormFooter));
            using var reopened = AccessDocument.Load(new MemoryStream(Save(app)));
            foreach (var module in original.Modules)
                Assert.Equal(module.Source, reopened.GetVbaProject().GetModule(module.Name).Source);
            foreach (var host in new[] { reopened.Forms["Inventory"], reopened.Reports["Summary"] }) {
                Assert.Equal("Status", Nodes(host.Definition!).Single(n => n.Name == "Note").Caption);
                Assert.DoesNotContain(Nodes(host.Definition!), n => n.Name is "Discard" or "Title" or "PageFooterSection");
                var bindings = Nodes(host.Definition!).SelectMany(n => n.EventBindings).ToArray();
                Assert.Equal(host.Name == "Inventory" ? 2 : 1, bindings.Length);
                Assert.All(bindings, binding => {
                    Assert.Equal(AccessEventKind.Click, binding.Kind);
                    Assert.Equal("[Event Procedure]", binding.Expression);
                });
            }
            report.CodeBehind("Private Sub Header_Click()\r\n    Dim localValue As Long\r\nEnd Sub\r\n");
            var unchanged = Save(app);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.Label("More", "Next", 100, 1000, 1200, 320)));
            Assert.Equal(unchanged, Save(app));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void RecordLayoutEditsPreserveClassStreamsAndProtectGroupEventTargets(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var table = model.Tables.Add("Items");
            var batch = table.Columns.Add("Batch", AccessDataType.Int32);
            var units = table.Columns.Add("Units", AccessDataType.Int32);
            model.Queries.Add("Listing", new AccessSelect(batch, units));
            model.Queries.Add("OnlyBatch", new AccessSelect(batch));
            model.Queries.Add("OnlyUnits", new AccessSelect(units));
            var other = model.Tables.Add("Other");
            model.Queries.Add("OtherListing", new AccessSelect(other.Columns.Add("Batch", AccessDataType.Int32),
                other.Columns.Add("Units", AccessDataType.Int32)));
            using var app = model.BuildApplication();
            var fields = app.Tables["Items"].Columns;
            var report = app.Reports.Add("Summary", new AccessDesign("Items").Bind(app.Tables["Items"])
                .TextBox("Quantity", fields["Units"], 100, 100, 1200, 360));
            report.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            var before = Save(app);
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Queries["OnlyBatch"])));
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Queries["OtherListing"])));
            Assert.Equal(before, Save(app));
            void CheckSource(string name, Guid target) {
                Assert.Equal(name, report.Definition!.RecordSource);
                Assert.Equal(target, Assert.Single(app.Dependencies, d =>
                    d.SourceObjectId == report.Id && d.Kind == "record-source").TargetObjectId);
            }
            using (app.BeginUpdate()) {
                report.EditLayout(d => d.Bind(app.Queries["OnlyUnits"]));
                CheckSource("OnlyUnits", app.Queries["OnlyUnits"].Id);
            }
            CheckSource("Items", app.Tables["Items"].Id);
            Assert.Equal(before, Save(app));
            report.EditLayout(d => d.Bind(app.Queries["OnlyUnits"]));
            report.EditLayout(d => d.Bind(app.Queries["Listing"]));
            CheckSource("Listing", app.Queries["Listing"].Id);
            report.EditLayout(d => d.GroupBy(fields["Batch"], 420, 420).OrderBy(fields["Units"])
                .Label("BatchTitle", "Batch", 100, 20, 1200, 320, AccessSection.GroupHeader));
            report.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\nEnd Sub\r\n" +
                "Private Sub BatchTitle_Click()\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "BatchTitle");
            var grouped = Save(app);
            Assert.Throws<ArgumentException>(() => report.EditLayout(d => d.Bind(app.Queries["OnlyUnits"])));
            Assert.Throws<NotSupportedException>(() => report.EditLayout(d => d.RemoveGrouping()));
            Assert.Equal(grouped, Save(app));
            var streams = app.ApplicationStreams.Where(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase))
                .ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.NotEmpty(streams);
            report.EditLayout(d => d.Bind(app.Tables["Items"]).RemoveOrdering());
            CheckSource("Items", app.Tables["Items"].Id);
            using var copy = AccessDocument.Load(new MemoryStream(Save(app)));
            var subject = copy.Reports["Summary"];
            var root = subject.Definition!;
            Assert.Equal("Items", root.RecordSource);
            Assert.Contains(root.Children, n => n.GroupSource == "Batch");
            Assert.DoesNotContain(root.Children, n => n.OrderSource != null);
            Assert.Equal(AccessEventKind.Click, Assert.Single(Nodes(root).Single(n => n.Name == "BatchTitle").EventBindings).Kind);
            Assert.Throws<NotSupportedException>(() => subject.PrepareReport());
            foreach (var stream in streams)
                Assert.Equal(stream.Value, copy.ApplicationStreams.Single(s => s.Path == stream.Key).Payload.GetBytes());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void LayoutEditsRetainInputEventsAndRejectMismatchedParametersAtomically(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = model.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items")
                .Button("Done", "Close", 100, 100, 1200, 360));
            const string key = "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)\r\nEnd Sub\r\n";
            const string mouse = "Private Sub Done_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)\r\nEnd Sub\r\n";
            form.CodeBehind(key + mouse);
            form.SetEventBinding(AccessEventKind.KeyDown, "[Event Procedure]");
            form.SetEventBinding(AccessEventKind.MouseUp, "[Event Procedure]", "Done");
            void AddStatus(AccessDesign design) => design.Label("Status", "Ready", 100, 650, 1400, 320);
            foreach (var invalid in new[] {
                key.Replace("KeyCode", "KeyAscii") + mouse,
                key + mouse.Replace("X As Single", "X As Double"),
                key + mouse.Replace("Button As Integer, Shift As Integer", "Shift As Integer, Button As Integer")
            }) {
                form.CodeBehind(invalid);
                var before = Save(app);
                Assert.Throws<NotSupportedException>(() => form.EditLayout(AddStatus));
                Assert.Equal(before, Save(app));
            }
            form.CodeBehind(key + mouse);
            var original = app.GetVbaProject().GetModule("Form_Inventory").Source;
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveControl("Done")));
            form.EditLayout(AddStatus);
            using var copy = AccessDocument.Load(new MemoryStream(Save(app)));
            Assert.Equal(original, copy.GetVbaProject().GetModule("Form_Inventory").Source);
            var root = copy.Forms["Inventory"].Definition!;
            Assert.Equal(AccessEventKind.KeyDown, Assert.Single(root.EventBindings).Kind);
            Assert.Equal(AccessEventKind.MouseUp, Assert.Single(Nodes(root).Single(n => n.Name == "Done").EventBindings).Kind);
            Assert.Contains(Nodes(root), n => n.Name == "Status");
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void LayoutEditsRequireExactHostAndControlEventSignatures(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items")
                .TextBox("Product", app.Tables["Items"].Columns["Item"], 100, 100, 1200, 360));
            const string open = "Private Sub Form_Open(Cancel As Integer)\r\n    ' Retain me\r\nEnd Sub\r\n";
            const string change = "Private Sub Product_Change()\r\nEnd Sub\r\n";
            const string dbl = "Private Sub Product_DblClick(Cancel As Integer)\r\nEnd Sub\r\n";
            form.CodeBehind(open + change + dbl);
            form.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            form.SetEventBinding(AccessEventKind.Change, "[Event Procedure]", "Product");
            form.SetEventBinding(AccessEventKind.DoubleClick, "[Event Procedure]", "Product");
            void AddNote(AccessDesign design) => design.Label("Note", "Status", 100, 650, 1400, 320);
            foreach (string invalid in new[] {
                open.Replace("Form_Open", "Report_Open") + change + dbl,
                open.Replace("Cancel As Integer", "Cancel As Long") + change + dbl,
                open + change + dbl.Replace("DblClick", "DoubleClick"),
                open + change, open + change + dbl + "Private Sub Form_Load()\r\nEnd Sub\r\n",
                open + change.Replace("End Sub", "Dim x As Integer\r\nEnd Sub") + dbl
            }) {
                form.CodeBehind(invalid);
                var before = Save(app);
                Assert.Throws<NotSupportedException>(() => form.EditLayout(AddNote));
                Assert.Equal(before, Save(app));
            }
            form.CodeBehind(open + change + dbl);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveControl("Product")));
            string original = app.GetVbaProject().GetModule("Form_Inventory").Source;
            form.EditLayout(AddNote);
            using var loaded = AccessDocument.Load(new MemoryStream(Save(app)));
            Assert.Equal(original, loaded.GetVbaProject().GetModule("Form_Inventory").Source);
            var root = loaded.Forms["Inventory"].Definition!;
            Assert.Equal(AccessEventKind.Open, Assert.Single(root.EventBindings).Kind);
            var product = Nodes(root).Single(n => n.Name == "Product");
            Assert.Contains(product.EventBindings, e => e.Kind == AccessEventKind.DoubleClick);
            Assert.Contains(product.EventBindings, e => e.Kind == AccessEventKind.Change);
            Assert.Contains(Nodes(root), n => n.Name == "Note");
        }

        [Theory]
        [InlineData("Form")]
        [InlineData("Report")]
        [InlineData("1Product")]
        public void LayoutEditsRejectAmbiguousOrInvalidControlProcedurePrefixes(string control) {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items")
                .TextBox(control, app.Tables["Items"].Columns["Item"], 100, 100, 1200, 360));
            form.CodeBehind($"Private Sub {control}_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", control);
            var before = Save(app);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.Label("Note", "Status", 100, 650, 1400, 320)));
            Assert.Equal(before, Save(app));
        }

        [Fact]
        public void DesktopTextSourceEditsRetainEventTargetAndRefreshFieldReferences() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub DisplayName2_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "DisplayName2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var id = document.Tables["Contacts"].Columns["Id"];
            AccessDesignerNode Box(AccessDesigner host) => Nodes(host.Definition!).Single(n => n.Name == "DisplayName2");
            var before = Save(document);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l =>
                l.RemoveControl("DisplayName2").TextBox("DisplayName2", id, 120, 720, 3000, 360)));
            Assert.Throws<ArgumentException>(() => form.BindTextBox("DisplayName2", document.Tables["Groups"].Columns["Id"]));
            Assert.Throws<NotSupportedException>(() => form.SetTextBoxExpression("DisplayName2", AccessExpression.Parse("=Sum([Id])")));
            Assert.Throws<ArgumentException>(() => form.SetTextBoxExpression("DisplayName2", AccessExpression.Parse("=[Missing]*2")));
            Assert.Equal(before, Save(document));

            using (document.BeginUpdate()) {
                form.BindTextBox("DisplayName2", id);
                Assert.Equal("Id", Box(form).ControlSource);
                Assert.Contains(document.Dependencies, d => d.SourceObjectId == form.Id &&
                    d.Kind == "control-source" && d.TargetObjectId == id.Id);
            }
            Assert.Equal("DisplayName", Box(form).ControlSource);
            form.SetTextBoxExpression("DisplayName2", AccessExpression.Parse("=[Id]+[GroupId]"));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Forms["BoundForm2"];
            Assert.Equal("=[Id]+[GroupId]", Box(saved).ControlSource);
            Assert.Equal(AccessEventKind.AfterUpdate, Assert.Single(Box(saved).EventBindings).Kind);
            foreach (var name in new[] { "Id", "GroupId" })
                Assert.Contains(copy.Dependencies, d => d.SourceObjectId == saved.Id &&
                    d.Kind == "expression-field" && d.TargetObjectId == copy.Tables["Contacts"].Columns[name].Id);
            Assert.DoesNotContain(copy.Dependencies, d => d.SourceObjectId == saved.Id &&
                d.TargetObjectId == copy.Tables["Contacts"].Columns["DisplayName"].Id);
            saved.BindTextBox("DisplayName2", copy.Tables["Contacts"].Columns["DisplayName"]);
            Assert.Equal(baseline.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void CompactFormTabOrderIsIndependentOfDrawingOrderAndSurvivesInputEdits() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub DisplayName2_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "DisplayName2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var original = Save(document);
            Assert.Equal(new[] { "DisplayName2", "GroupChoice2" }, form.GetTabOrder());
            foreach (var invalid in new[] {
                new[] { "DisplayName2" }, new[] { "DisplayName2", "displayname2" },
                new[] { "Title2", "GroupChoice2" }, new[] { "GroupChoice2", "Missing" }
            }) Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.TabOrder(invalid)));
            Assert.Equal(original, Save(document));

            form.EditLayout(l => l.TabOrder("groupchoice2", "DisplayName2"));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Forms["BoundForm2"];
            Assert.Equal(new[] { "GroupChoice2", "DisplayName2" }, saved.GetTabOrder());
            var controls = saved.Definition!.Children.Single(n => n.Name == "Detail").Children;
            Assert.Equal(new[] { "Title2", "DisplayName2", "GroupChoice2" }, controls.Select(c => c.Name));
            Assert.Equal("[Event Procedure]", Assert.Single(controls[1].EventBindings).Expression);
            var id = copy.Tables["Contacts"].Columns["Id"];
            saved.EditLayout(l => l.TextBox("NumberBox", id, 120, 1920, 3000, 360));
            Assert.Equal(new[] { "NumberBox", "GroupChoice2", "DisplayName2" }, saved.GetTabOrder());
            saved.EditLayout(l => l.RemoveControl("NumberBox").TabOrder("DisplayName2", "GroupChoice2"));
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void CompactTextInputsKeepBindingsAndEventsWhenEarlierTabsAreRemoved() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub GroupChoice2_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "GroupChoice2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var id = document.Tables["Contacts"].Columns["Id"];
            form.EditLayout(l => l.TextBox("NumberBox", id, 120, 1920, 3000, 360)
                .CalculatedTextBox("DoubleBox", AccessExpression.Parse("=[Id]*2"), 120, 2520, 3000, 360));
            form.CodeBehind("Private Sub GroupChoice2_AfterUpdate()\r\nEnd Sub\r\n" +
                "Private Sub NumberBox_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "NumberBox");
            static AccessDesignerNode[] Inputs(AccessDesigner host) => host.Definition!.Children.Single(n => n.Name == "Detail")
                .Children.Where(n => n.NativeKind is 109 or 111).ToArray();
            static byte[] Identity(AccessDesignerNode node) => node.Properties.Single(p => p.NativeCode == 376).Payload.GetBytes();
            static object? Tab(AccessDesignerNode node) => node.Properties.SingleOrDefault(p => p.NativeCode == 261)?.Value;
            var inputs = Inputs(form);
            Assert.Equal(new[] { "DisplayName2", "NumberBox", "DoubleBox", "GroupChoice2" }, inputs.Select(n => n.Name));
            Assert.Equal(new object?[] { null, (short)1, (short)2, (short)3 }, inputs.Select(Tab));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Forms["BoundForm2"];
            Assert.Throws<NotSupportedException>(() => saved.EditLayout(l => l.RemoveControl("NumberBox")));
            saved.EditLayout(l => l.RemoveControl("DisplayName2"));
            Assert.Equal(new object?[] { null, (short)1, (short)2 }, Inputs(saved).Select(Tab));
            Assert.Equal(Identity(inputs[2]), Identity(Inputs(saved)[1]));
            Assert.Equal("=[Id]*2", Inputs(saved)[1].ControlSource);
            saved.EditLayout(l => l.RemoveControl("DoubleBox"));
            var retained = Inputs(saved);
            Assert.Equal(new object?[] { null, (short)1 }, retained.Select(Tab));
            Assert.Equal(Identity(inputs[1]), Identity(retained[0]));
            Assert.Equal("Id", retained[0].ControlSource);
            Assert.Equal("[Event Procedure]", Assert.Single(retained[0].EventBindings).Expression);
            Assert.Equal(Identity(inputs[3]), Identity(retained[1]));
            Assert.Equal("[Event Procedure]", Assert.Single(retained[1].EventBindings).Expression);
            Assert.Throws<NotSupportedException>(() => saved.EditLayout(l => l.RemoveControl("GroupChoice2")));
        }

        [Fact]
        public void DesktopTextReplacementRetainsComboPositionAndRejectsUnresolvedReferences() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub GroupChoice2_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "GroupChoice2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var id = document.Tables["Contacts"].Columns["Id"];
            var original = Save(document);
            Assert.Throws<NotSupportedException>(() => document.Forms["BoundForm1"].EditLayout(l =>
                l.RemoveControl("DisplayName1").TextBox("Identifier", id, 120, 720, 3000, 360)));
            using (document.BeginUpdate()) {
                form.EditLayout(l => l.RemoveControl("DisplayName2")
                    .TextBox("FirstBox", id, 120, 720, 3000, 360).TextBox("SecondBox", id, 120, 2000, 3000, 360));
                Assert.Equal(new[] { "FirstBox", "SecondBox" }, Nodes(form.Definition!)
                    .Where(n => n.NativeKind == 109 && n.Name != null).Select(n => n.Name));
            }
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l =>
                l.RemoveControl("DisplayName2").TextBox("Overlap", id, 120, 1300, 3000, 360)));
            Assert.Equal(original, Save(document));

            form.EditLayout(l => l.RemoveControl("DisplayName2").TextBox("ContactNumber", id, 160, 750, 3100, 380));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Forms["BoundForm2"];
            var controls = saved.Definition!.Children.Single(n => n.Name == "Detail").Children;
            Assert.Equal(new[] { "Title2", "ContactNumber", "GroupChoice2" }, controls.Select(c => c.Name));
            Assert.Equal("Id", controls[1].ControlSource);
            Assert.Equal(160, controls[1].Left);
            Assert.Equal(380, controls[1].Height);
            saved.EditLayout(l => l.RemoveControl("ContactNumber")
                .CalculatedTextBox("Combined", AccessExpression.Parse("=[GroupId]*2"), 120, 720, 3000, 360));
            saved.EditLayout(l => l.Label("Notes", "Enter notes", 120, 1900, 3000, 350));
            using var result = AccessDocument.Load(new MemoryStream(Save(copy)));
            var detail = result.Forms["BoundForm2"].Definition!.Children.Single(n => n.Name == "Detail");
            Assert.Equal(new[] { "Title2", "Combined", "GroupChoice2", "Notes" }, detail.Children.Select(c => c.Name));
            Assert.Equal("=[GroupId]*2", detail.Children[1].ControlSource);
            Assert.Equal("SELECT Id, Label FROM Groups; ", detail.Children[2].RowSource);
            Assert.Equal("[Event Procedure]", Assert.Single(detail.Children[2].EventBindings).Expression);
        }

        [Fact]
        public void DesktopLookupChangePreservesBoundFieldIdentityEventsAndClass() {
            using var database = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = database.Forms["BoundForm2"];
            form.CodeBehind("Private Sub GroupChoice2_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "GroupChoice2");
            var project = database.GetVbaProject();
            project.DeleteModule("DesignerModule");
            database.SetVbaProject(project);
            var fields = database.Tables["Contacts"].Columns;
            var id = fields["Id"];
            var label = fields["DisplayName"];
            var original = Save(database);
            var streams = database.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            AccessDesignerNode Choice(AccessDesigner host) => Nodes(host.Definition!).Single(n => n.Name == "GroupChoice2");
            var identity = Choice(form).Properties.Single(p => p.NativeCode == 376).Payload.GetBytes();
            Assert.Throws<NotSupportedException>(() => database.Forms["BoundForm1"].SetComboBoxRowSource("GroupChoice1", id, label));
            Assert.Throws<NotSupportedException>(() => form.SetComboBoxRowSource("DisplayName2", id, label));
            Assert.Throws<ArgumentException>(() => form.SetComboBoxRowSource("GroupChoice2", label, id));
            Assert.Throws<ArgumentException>(() => form.SetComboBoxRowSource("GroupChoice2", database.Tables["Groups"].Columns["Id"], label));
            using (database.BeginUpdate()) {
                form.SetComboBoxRowSource("GroupChoice2", id, label);
                Assert.Equal("SELECT [Id], [DisplayName] FROM [Contacts]; ", Choice(form).RowSource);
            }
            Assert.Equal(original, Save(database));

            form.SetComboBoxRowSource("GroupChoice2", id, label);
            using var copy = AccessDocument.Load(new MemoryStream(Save(database)));
            var saved = copy.Forms["BoundForm2"];
            var choice = Choice(saved);
            Assert.Equal("SELECT [Id], [DisplayName] FROM [Contacts]; ", choice.RowSource);
            Assert.Equal("Table/Query", choice.RowSourceType);
            Assert.Equal("GroupId", choice.ControlSource);
            Assert.Equal(identity, choice.Properties.Single(p => p.NativeCode == 376).Payload.GetBytes());
            Assert.Equal("[Event Procedure]", Assert.Single(choice.EventBindings).Expression);
            Assert.Equal(streams.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                if (stream.Path != saved.StoragePath + "Blob")
                    Assert.Equal(streams[stream.Path], stream.Payload.GetBytes());

            var groups = copy.Tables["Groups"].Columns;
            saved.SetComboBoxRowSource("GroupChoice2", groups["Id"], groups["Label"]);
            Assert.Equal("SELECT [Id], [Label] FROM [Groups]; ", Choice(saved).RowSource);
        }

        [Fact]
        public void CompactLookupRemovalRenumbersRemainingControlsWithoutRecreatingEventTargets() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            document.Forms["BoundForm1"].CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            document.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var fields = document.Tables["Contacts"].Columns;
            var groups = document.Tables["Groups"].Columns;
            form.EditLayout(l => l.ComboBox("Person", fields["GroupId"], fields["Id"], fields["DisplayName"], 120, 1920, 3000, 360)
                .ComboBox("OtherGroup", fields["GroupId"], groups["Id"], groups["Label"], 120, 2520, 3000, 360));
            form.CodeBehind("Private Sub OtherGroup_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "OtherGroup");
            var before = Save(document);
            var original = Nodes(form.Definition!).Single(n => n.Name == "OtherGroup");
            byte[] Identity(AccessDesignerNode node) => node.Properties.Single(p => p.NativeCode == 376).Payload.GetBytes();
            var identity = Identity(original);
            Assert.Equal((short)3, original.Properties.Single(p => p.NativeCode == 261).Value);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.RemoveControl("OtherGroup")));
            using (document.BeginUpdate()) {
                form.EditLayout(l => l.RemoveControl("Person"));
                Assert.Equal((short)2, Nodes(form.Definition!).Single(n => n.Name == "OtherGroup")
                    .Properties.Single(p => p.NativeCode == 261).Value);
            }
            Assert.Equal(before, Save(document));
            form.EditLayout(l => l.RemoveControl("Person").RemoveControl("DisplayName2"));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Forms["BoundForm2"];
            var combos = saved.Definition!.Children.Single(n => n.Name == "Detail").Children.Where(n => n.NativeKind == 111).ToArray();
            Assert.Equal(2, combos.Length);
            Assert.DoesNotContain(combos[0].Properties, p => p.NativeCode == 261);
            Assert.Equal((short)1, combos[1].Properties.Single(p => p.NativeCode == 261).Value);
            Assert.Equal(identity, Identity(combos[1]));
            Assert.Equal(original.RowSource, combos[1].RowSource);
            Assert.Equal("[Event Procedure]", Assert.Single(combos[1].EventBindings).Expression);
            saved.EditLayout(l => l.RemoveControl("GroupChoice2"));
            var last = saved.Definition!.Children.Single(n => n.Name == "Detail").Children.Single(n => n.NativeKind == 111);
            Assert.Equal(identity, Identity(last));
            Assert.DoesNotContain(last.Properties, p => p.NativeCode == 261);
        }

        [Fact]
        public void CompactFormComboInsertionPreservesTheClassAndUsesTheRemainingTabSlot() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub Title2_Click()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Title2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var contacts = document.Tables["Contacts"].Columns;
            var groups = document.Tables["Groups"].Columns;
            AccessDesign AddLookup(AccessDesign layout) => layout.ComboBox("ChooseGroup", contacts["GroupId"],
                groups["Id"], groups["Label"], 120, 1320, 3000, 360);
            var original = Save(document);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => AddLookup(l)));
            Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.RemoveControl("GroupChoice2")
                .ComboBox("Wrong", contacts["DisplayName"], groups["Id"], groups["Label"], 120, 1320, 3000, 360)));
            Assert.Throws<ArgumentException>(() => form.EditLayout(l => l.RemoveControl("GroupChoice2")
                .ComboBox("Wrong", contacts["GroupId"], groups["Id"], contacts["DisplayName"], 120, 1320, 3000, 360)));
            using (document.BeginUpdate()) {
                form.EditLayout(l => AddLookup(l.RemoveControl("GroupChoice2").RemoveControl("DisplayName2")));
                var only = Nodes(form.Definition!).Single(n => n.Name == "ChooseGroup");
                Assert.DoesNotContain(only.Properties, p => p.NativeCode == 261);
            }
            Assert.Equal(original, Save(document));

            form.EditLayout(l => l.RemoveControl("GroupChoice2"));
            form.EditLayout(l => AddLookup(l));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Forms["BoundForm2"];
            var combo = Nodes(saved.Definition!).Single(n => n.Name == "ChooseGroup");
            Assert.Equal("GroupId", combo.ControlSource);
            Assert.Equal("SELECT [Id], [Label] FROM [Groups]; ", combo.RowSource);
            Assert.Equal((short)1, combo.Properties.Single(p => p.NativeCode == 261).Value);
            Assert.Equal(baseline.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                if (stream.Path != form.StoragePath + "Blob")
                    Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
            saved.EditLayout(l => l.RemoveControl("ChooseGroup"));
            Assert.DoesNotContain(Nodes(saved.Definition!), n => n.Name == "ChooseGroup");
        }

        [Fact]
        public void RemovingAComboWithoutEventsPreservesTheClassAndTheRemainingInputSlot() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub Title2_Click()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Title2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var original = Save(document);
            Assert.Throws<NotSupportedException>(() => document.Forms["BoundForm1"].EditLayout(l => l.RemoveControl("GroupChoice1")));
            using (document.BeginUpdate()) {
                form.EditLayout(l => l.RemoveControl("GroupChoice2"));
                Assert.DoesNotContain(Nodes(form.Definition!), n => n.Name == "GroupChoice2");
            }
            Assert.Equal(original, Save(document));

            form.EditLayout(l => l.RemoveControl("GroupChoice2"));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var host = copy.Forms["BoundForm2"];
            Assert.Equal("DisplayName", Nodes(host.Definition!).Single(n => n.Name == "DisplayName2").ControlSource);
            host.EditLayout(l => l.RemoveControl("DisplayName2"));
            host.EditLayout(l => l.TextBox("Updated", copy.Tables["Contacts"].Columns["Id"], 120, 720, 3000, 360));
            using var saved = AccessDocument.Load(new MemoryStream(Save(copy)));
            var detail = saved.Forms["BoundForm2"].Definition!.Children.Single(n => n.Name == "Detail");
            Assert.Equal(new[] { "Title2", "Updated" }, detail.Children.Select(c => c.Name));
            Assert.Equal("[Event Procedure]", Assert.Single(detail.Children[0].EventBindings).Expression);
            Assert.Equal("Id", detail.Children[1].ControlSource);
            Assert.Equal(baseline.Count, saved.ApplicationStreams.Count);
            foreach (var stream in saved.ApplicationStreams)
                if (stream.Path != form.StoragePath + "Blob")
                    Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void DesktopTextRemovalAndReinsertionShiftOnlyTheRetainedComboTabIndex() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm2"];
            form.CodeBehind("Private Sub GroupChoice2_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "GroupChoice2");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            AccessDesignerNode Combo(AccessDesigner host) => Nodes(host.Definition!).Single(n => n.Name == "GroupChoice2");
            byte[] Identity(AccessDesignerNode control) => control.Properties.Single(p => p.NativeCode == 376).Payload.GetBytes();
            var identity = Identity(Combo(form));
            void CheckRetained(AccessDocument copy, bool second) {
                var combo = Combo(copy.Forms["BoundForm2"]);
                Assert.Equal(identity, Identity(combo));
                Assert.Equal("GroupId", combo.ControlSource);
                Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
                Assert.Equal("[Event Procedure]", Assert.Single(combo.EventBindings).Expression);
                var index = combo.Properties.SingleOrDefault(p => p.NativeCode == 261);
                if (second) Assert.Equal((short)1, index!.Value);
                else Assert.Null(index);
                Assert.Equal(baseline.Count, copy.ApplicationStreams.Count);
                foreach (var stream in copy.ApplicationStreams)
                    if (stream.Path != form.StoragePath + "Blob")
                        Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
            }

            var before = Save(document);
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.RemoveControl("GroupChoice2")));
            using (document.BeginUpdate()) {
                form.EditLayout(l => l.RemoveControl("DisplayName2"));
                CheckRetained(document, false);
            }
            Assert.Equal(before, Save(document));
            form.EditLayout(l => l.RemoveControl("DisplayName2").RemoveControl("Title2"));
            using var removed = AccessDocument.Load(new MemoryStream(Save(document)));
            CheckRetained(removed, false);
            var single = removed.Forms["BoundForm2"];
            Assert.Equal("GroupChoice2", Assert.Single(single.Definition!.Children.Single(n => n.Name == "Detail").Children).Name);
            single.EditLayout(l => l.CalculatedTextBox("Number", AccessExpression.Parse("=[Id]+1"), 120, 720, 3000, 360));
            using var restored = AccessDocument.Load(new MemoryStream(Save(removed)));
            CheckRetained(restored, true);
            var detail = restored.Forms["BoundForm2"].Definition!.Children.Single(n => n.Name == "Detail");
            Assert.Equal(new[] { "Number", "GroupChoice2" }, detail.Children.Select(n => n.Name));
            Assert.Equal("=[Id]+1", detail.Children[0].ControlSource);
        }

        [Fact]
        public void DesktopLabelsPreserveControlTemplatesClassTargetsAndQueryParameters() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm1"];
            var report = document.Reports["BoundReport"];
            form.CodeBehind("Private Sub GroupChoice1_AfterUpdate()\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "[Event Procedure]", "GroupChoice1");
            report.CodeBehind("Private Sub Label0_Click()\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Label0");
            // An unrelated standard module prevents a complete reference inventory.
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.RemoveControl("Title1")));
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var original = Save(document);
            Assert.Throws<NotSupportedException>(() => report.EditLayout(l => l.RemoveControl("Label0")
                .Label("Label0", "Replacement", 120, 100, 3000, 350)));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.RemoveControl("GroupChoice1")));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.Label("Overlap", "Oops", 120, 1300, 500, 300)));
            Assert.Throws<NotSupportedException>(() => report.EditLayout(l => l.RemovePageSections()));
            Assert.Equal(original, Save(document));

            form.EditLayout(l => l.Label("Notes", "Enter notes", 120, 1900, 3000, 350));
            report.EditLayout(l => l.Label("TopTitle", "Contacts", 120, 100, 3000, 350, AccessSection.PageHeader)
                .Label("EndNote", "End", 120, 100, 3000, 350, AccessSection.PageFooter)
                .Label("Middle", new string('Ł', 128), 120, 800, 3000, 350));
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var query = copy.Queries["ContactQuery"];
            Assert.Equal("[pId]", Assert.Single(query.Parameters).Name);
            Assert.StartsWith("PARAMETERS [pId] Long;", query.Sql);
            Assert.Contains("WHERE Id=[pId]", query.Sql);
            var contacts = copy.Forms["BoundForm1"];
            var summary = copy.Reports["BoundReport"];
            var combo = Nodes(contacts.Definition!).Single(n => n.Name == "GroupChoice1");
            Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
            Assert.Equal("[Event Procedure]", Assert.Single(combo.EventBindings).Expression);
            Assert.Equal("Enter notes", Nodes(contacts.Definition!).Single(n => n.Name == "Notes").Caption);
            var sections = summary.Definition!.Children.Where(n => n.Name != null).ToDictionary(n => n.Name!);
            Assert.Equal("Contacts", Assert.Single(sections["PageHeaderSection"].Children).Caption);
            Assert.Equal("End", Assert.Single(sections["PageFooterSection"].Children).Caption);
            Assert.Equal(new string('Ł', 128), sections["Detail"].Children.Single(n => n.Name == "Middle").Caption);
            Assert.Equal("[Event Procedure]", Assert.Single(sections["Detail"].Children.Single(n => n.Name == "Label0").EventBindings).Expression);
            Assert.Equal(baseline.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                if (stream.Path != contacts.StoragePath + "Blob" && stream.Path != summary.StoragePath + "Blob")
                    Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());

            contacts.EditLayout(l => l.RemoveControl("Notes"));
            summary.EditLayout(l => l.RemoveControl("TopTitle").RemoveControl("EndNote").RemoveControl("Middle"));
            using var restored = AccessDocument.Load(new MemoryStream(Save(copy)));
            Assert.Equal(baseline.Count, restored.ApplicationStreams.Count);
            foreach (var stream in restored.ApplicationStreams)
                Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void CompactClassBindingsKeepDocumentIdentitiesAndVbaStreamsIntact() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm1"];
            var report = document.Reports["BoundReport"];
            const string procedure = "[Event Procedure]";
            const string formSource = "Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n" +
                "Private Sub GroupChoice1_AfterUpdate()\r\nEnd Sub\r\n";
            const string reportSource = "Private Sub Report_Close()\r\nEnd Sub\r\n" +
                "Private Sub Label0_Click()\r\nEnd Sub\r\n";
            var before = Save(document);
            using (document.BeginUpdate()) {
                form.CodeBehind(formSource);
                form.SetEventBinding(AccessEventKind.Open, procedure);
                Assert.Equal(procedure, Assert.Single(form.Definition!.EventBindings).Expression);
            }
            Assert.Equal(before, Save(document));
            Assert.Throws<InvalidOperationException>(() => form.SetEventBinding(AccessEventKind.Open, procedure));

            form.CodeBehind(formSource);
            report.CodeBehind(reportSource);
            var baseline = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var project = document.GetVbaProject();
            form.SetEventBinding(AccessEventKind.Open, procedure);
            form.SetEventBinding(AccessEventKind.AfterUpdate, procedure, "GroupChoice1");
            report.SetEventBinding(AccessEventKind.Close, procedure);
            report.SetEventBinding(AccessEventKind.Click, procedure, "Label0");
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var copied = copy.GetVbaProject();
            foreach (var name in new[] { "Form_BoundForm1", "Report_BoundReport" }) {
                Assert.Equal(OfficeVbaModuleKind.Document, copied.GetModule(name).Kind);
                Assert.Equal(project.GetModule(name).Source, copied.GetModule(name).Source);
            }
            var boundForm = copy.Forms["BoundForm1"];
            var boundReport = copy.Reports["BoundReport"];
            Assert.Equal(procedure, Assert.Single(boundForm.Definition!.EventBindings).Expression);
            Assert.Equal(procedure, Assert.Single(boundReport.Definition!.EventBindings).Expression);
            var combo = Nodes(boundForm.Definition).Single(n => n.Name == "GroupChoice1");
            Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
            Assert.Equal(procedure, Assert.Single(combo.EventBindings).Expression);
            var label = Nodes(boundReport.Definition).Single(n => n.Name == "Label0");
            Assert.Equal(procedure, Assert.Single(label.EventBindings).Expression);
            Assert.Equal(baseline.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                if (stream.Path != boundForm.StoragePath + "Blob" && stream.Path != boundReport.StoragePath + "Blob")
                    Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());

            form.SetCaption("Contacts");
            form.SetControlBounds("GroupChoice1", 160, 1350, 3080, 410);
            report.SetCaption("Products", "Label0");
            report.SetControlBounds("Label0", 110, 150, 3910, 410);
            report.SetWidth(4050);
            using var edited = AccessDocument.Load(new MemoryStream(Save(document)));
            var contacts = edited.Forms["BoundForm1"].Definition!;
            var products = edited.Reports["BoundReport"].Definition!;
            Assert.Equal("Contacts", contacts.Caption);
            Assert.Equal(4050, products.Width);
            var choice = Nodes(contacts).Single(n => n.Name == "GroupChoice1");
            var title = Nodes(products).Single(n => n.Name == "Label0");
            Assert.Equal(160, choice.Left);
            Assert.Equal(combo.RowSource, choice.RowSource);
            Assert.Equal("Products", title.Caption);
            Assert.Equal(3910, title.Width);
            foreach (var node in new[] { contacts, products, choice, title })
                Assert.Equal(procedure, Assert.Single(node.EventBindings).Expression);
            Assert.Equal(baseline.Count, edited.ApplicationStreams.Count);
            foreach (var stream in edited.ApplicationStreams)
                if (stream.Path != form.StoragePath + "Blob" && stream.Path != report.StoragePath + "Blob")
                    Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());

            boundForm.SetEventBinding(AccessEventKind.Open, null);
            boundForm.SetEventBinding(AccessEventKind.AfterUpdate, null, "GroupChoice1");
            boundReport.SetEventBinding(AccessEventKind.Close, null);
            boundReport.SetEventBinding(AccessEventKind.Click, null, "Label0");
            Assert.Throws<NotSupportedException>(() => boundForm.SetCaption("Still has a class"));
            Assert.Throws<NotSupportedException>(() => boundReport.SetWidth(8000));
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(baseline[stream.Path], stream.Payload.GetBytes());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void DesignerOptionsAndErrorResponsesSurviveBoundFormAndReportEdits(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items").Label("Title", "Products", 100, 100, 1200, 360));
            var report = app.Reports.Add("Listing", new AccessDesign("Items").Label("Heading", "Products", 100, 100, 1200, 360));
            const string options = "Option Compare Database ' Keep database comparison\r\nOption Explicit\r\n";
            const string handler = "_Error(DataErr As Integer, byref\tResponse As Integer) ' Handler\r\n";
            form.CodeBehind(options + "Private Sub Form" + handler + "    Response = 0 ' Continue\r\nEnd Sub\r\n");
            report.CodeBehind(options + "Private Sub Report" + handler + "    response=1 ' Display\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Error, "[Event Procedure]");
            report.SetEventBinding(AccessEventKind.Error, "[Event Procedure]");
            var before = app.ApplicationStreams.Where(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase))
                .ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.NotEmpty(before);
            form.EditLayout(l => l.Label("Remark", "Edited", 100, 600, 1200, 300));
            report.EditLayout(l => l.Label("Note", "Edited", 100, 600, 1200, 300));
            using var copy = AccessDocument.Load(new MemoryStream(Save(app)));
            foreach (var stream in before)
                Assert.Equal(stream.Value, copy.ApplicationStreams.Single(s => s.Path == stream.Key).Payload.GetBytes());
            foreach (var host in new[] { copy.Forms["Inventory"], copy.Reports["Listing"] }) {
                Assert.Equal(AccessEventKind.Error, Assert.Single(host.Definition!.EventBindings).Kind);
                Assert.Contains(Nodes(host.Definition!), n => n.Caption == "Edited");
            }
        }

        [Fact]
        public void CompactFormAllowsOptionsAndBoundErrorResponseWhenEditingTheCaption() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm1"];
            form.CodeBehind("Option Compare Database\r\nOption Explicit\r\n" +
                "Private Sub Form_Error(DataErr As Integer, Response As Integer)\r\nResponse = 1 ' Display\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Error, "[Event Procedure]");
            var source = document.GetVbaProject().GetModule("Form_BoundForm1").Source;
            form.SetCaption("Contacts");
            using var reopened = AccessDocument.Load(new MemoryStream(Save(document)));
            Assert.Equal("Contacts", reopened.Forms["BoundForm1"].Definition!.Caption);
            Assert.Equal(source, reopened.GetVbaProject().GetModule("Form_BoundForm1").Source);
        }

        [Theory]
        [InlineData("Option Explicit\r\nOPTION EXPLICIT\r\n", "Response = 1")]
        [InlineData("Option Compare Database\r\nOption Compare Text\r\n", "Response = 0")]
        [InlineData("Option Explicit: Call Other\r\n", "Response = 0")]
        [InlineData("", "Option Explicit")]
        [InlineData("", "Response = 2")]
        [InlineData("", "DataErr = 0")]
        [InlineData("", "Response = Me.Value")]
        [InlineData("", "Response = 1: Call Other ' comment")]
        [InlineData("", "Response = 0 ' comment\r\nCall Other")]
        public void UnsupportedErrorBodiesLeaveCompactClassAndFormUnchanged(string prologue, string body) {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm1"];
            form.CodeBehind(prologue + "Private Sub Form_Error(DataErr As Integer, Response As Integer)\r\n" + body + "\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Error, "[Event Procedure]");
            var before = Save(document);
            Assert.Throws<NotSupportedException>(() => form.SetCaption("Changed"));
            Assert.Equal(before, Save(document));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void LayoutEditsRetainLiteralEventArgumentsWithoutEvaluatingThem(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items").Label("Title", "Products", 100, 100, 1200, 360));
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\n    cancel = TRUE\r\nEnd Sub\r\n" +
                "Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)\r\nKeyCode=0\r\nEnd Sub\r\n" +
                "Private Sub Form_KeyPress(KeyAscii As Integer)\r\nKeyAscii = 0\r\nEnd Sub\r\n");
            foreach (var kind in new[] { AccessEventKind.Open, AccessEventKind.KeyDown, AccessEventKind.KeyPress })
                form.SetEventBinding(kind, "[Event Procedure]");
            var streams = app.ApplicationStreams.Where(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase))
                .ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.NotEmpty(streams);
            form.EditLayout(d => d.Label("Note", "Status", 100, 650, 1400, 320));
            using var edited = AccessDocument.Load(new MemoryStream(Save(app)));
            Assert.Contains(Nodes(edited.Forms["Inventory"].Definition!), n => n.Name == "Note");
            foreach (var stream in streams)
                Assert.Equal(stream.Value, edited.ApplicationStreams.Single(s => s.Path == stream.Key).Payload.GetBytes());
        }

        [Theory]
        [InlineData("Private Sub Form_Open()\r\nEnd Sub\r\n")]
        [InlineData("Private Sub Form_Open(Cancel As Integer)\r\nKeyCode = 0\r\nEnd Sub\r\n")]
        [InlineData("Private Sub Form_Open(Cancel As Integer)\r\nCancel = Me.Visible\r\nEnd Sub\r\n")]
        [InlineData("Private Sub Form_Open(Cancel As Integer)\r\nCancel = True: Call Other\r\nEnd Sub\r\n")]
        [InlineData("Private Sub Form_Open(Cancel As Integer)\r\nCancel = True\r\nCancel = False\r\nEnd Sub\r\n")]
        [InlineData("Private Sub Form_Open(Cancel As Integer)\r\nCancel = 1\r\nEnd Sub\r\n")]
        [InlineData("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\nPrivate Sub Form_Close()\r\nEnd Sub\r\n")]
        public void CompactPropertyEditsRejectUnqualifiedHandlersWithoutChangingTheDatabase(string source) {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = document.Forms["BoundForm1"];
            form.CodeBehind(source);
            form.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            var before = Save(document);
            Assert.Throws<NotSupportedException>(() => form.SetCaption("Contacts"));
            Assert.Throws<NotSupportedException>(() => form.SetWidth(3400));
            Assert.Equal(before, Save(document));
        }

        [Fact]
        public void CompactNamedMacrosPermitEditsButKeepEventDrivenPreviewsClosed() {
            using var db = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var form = db.Forms["BoundForm1"];
            var report = db.Reports["BoundReport"];
            using var other = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var original = Save(db);
            Assert.Throws<ArgumentException>(() => form.BindMacro(AccessEventKind.Open, other.Macros["StopHere"]));
            Assert.Throws<NotSupportedException>(() => form.BindMacro(AccessEventKind.Open, db.Macros["AutoExec"]));
            AccessMacro discarded;
            using (db.BeginUpdate()) {
                discarded = db.Macros.Add("Temporary", AccessMacroAction.StopMacro);
                form.BindMacro(AccessEventKind.Open, discarded);
            }
            Assert.Throws<InvalidOperationException>(() => form.BindMacro(AccessEventKind.Open, discarded));
            Assert.Equal(original, Save(db));
            var macro = db.Macros["StopHere"];
            form.BindMacro(AccessEventKind.Click, macro, "Title1");
            report.BindMacro(AccessEventKind.Open, macro);
            form.SetCaption("Contacts");
            report.SetCaption("Directory");
            Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            Assert.Throws<NotSupportedException>(() => form.CreateFormPreview("Contacts", new AccessRowValues(),
                System.Globalization.CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)));
            using var copy = AccessDocument.Load(new MemoryStream(Save(db)));
            var saved = copy.Forms["BoundForm1"];
            Assert.Equal("Contacts", saved.Definition!.Caption);
            Assert.Equal("Directory", copy.Reports["BoundReport"].Definition!.Caption);
            Assert.Equal("StopHere", Assert.Single(Nodes(saved.Definition!).Single(n => n.Name == "Title1").EventBindings).Expression);
            var audit = AccessAudit.Inspect(copy);
            Assert.Equal(2, audit.References.Count(r => r.Kind == "event-binding" && r.Status == "resolved" &&
                r.TargetKind == "macro" && r.TargetName == "StopHere"));
            saved.SetEventBinding(AccessEventKind.Click, "Missing", "Title1");
            var before = Save(copy);
            Assert.Throws<NotSupportedException>(() => saved.SetCaption("Rejected"));
            Assert.Equal(before, Save(copy));
            Assert.Contains(AccessAudit.Inspect(copy).References, r => r.SourceName == "BoundForm1" &&
                r.Kind == "event-binding" && r.Status == "unresolved" && r.TargetName == null);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void TypedMacroBindingsRemainAttachedToHostAndControlThroughEdits(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Items").Columns.Add("Item", AccessDataType.ShortText);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items").Button("Done", "OK", 100, 100, 1200, 360));
            var macro = app.Macros.Add("Review", AccessMacroAction.Beep, AccessMacroAction.StopMacro);
            form.SetEventBinding(AccessEventKind.Load, "FutureMacro");
            var unresolved = Assert.Single(app.Dependencies, d => d.Kind == "event-macro");
            Assert.Null(unresolved.TargetObjectId);
            using (app.BeginUpdate()) {
                var added = app.Macros.Add("FutureMacro", AccessMacroAction.StopMacro);
                Assert.Equal(added.Id, Assert.Single(app.Dependencies, d => d.Kind == "event-macro").TargetObjectId);
            }
            Assert.Null(Assert.Single(app.Dependencies, d => d.Kind == "event-macro").TargetObjectId);
            var retained = app.Macros.Add("FutureMacro", AccessMacroAction.Beep);
            Assert.Equal(retained.Id, Assert.Single(app.Dependencies, d => d.Kind == "event-macro").TargetObjectId);
            form.BindMacro(AccessEventKind.Load, macro);
            form.BindMacro(AccessEventKind.Click, macro, "Done");
            Assert.Equal(2, app.Dependencies.Count(d => d.SourceObjectId == form.Id && d.TargetObjectId == macro.Id));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(l => l.RemoveControl("Done")));
            form.EditLayout(l => l.Label("Remark", "Edited", 100, 600, 1200, 360));
            macro.SetActions(AccessMacroAction.StopMacro);
            using var copy = AccessDocument.Load(new MemoryStream(Save(app)));
            var host = copy.Forms["Inventory"];
            Assert.Equal("Review", Assert.Single(host.Definition!.EventBindings).Expression);
            Assert.Equal("Review", Assert.Single(Nodes(host.Definition!).Single(n => n.Name == "Done").EventBindings).Expression);
            Assert.Same(AccessMacroAction.StopMacro, Assert.Single(copy.Macros["Review"].Definition!.Actions));
            host.SetEventBinding(AccessEventKind.Click, null, "Done");
            Assert.Equal(copy.Macros["Review"].Id, Assert.Single(copy.Dependencies, d => d.Kind == "event-macro").TargetObjectId);
            host.EditLayout(l => l.RemoveControl("Done"));
            Assert.DoesNotContain(Nodes(host.Definition!), n => n.Name == "Done");
        }

        [Fact]
        public void CompactDesktopBindingsPreserveComboSqlAndClearBackToOriginalStreams() {
            using var document = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            var original = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var form = document.Forms["BoundForm1"];
            var report = document.Reports["BoundReport"];
            using (document.BeginUpdate()) {
                form.SetEventBinding(AccessEventKind.Open, "Temporary");
                Assert.Contains(form.Diagnostics, d => d.Code == "access.application.compact-events");
                Assert.Throws<NotSupportedException>(() => form.SetWidth(5000));
            }
            Assert.Empty(form.Definition!.EventBindings);
            Assert.False(document.IsModified);
            form.SetEventBinding(AccessEventKind.Open, "=Len(\"Żółć\")");
            form.SetEventBinding(AccessEventKind.Click, "InertLabel", "Title1");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "InertText", "DisplayName1");
            form.SetEventBinding(AccessEventKind.Click, "OldCombo", "GroupChoice1");
            form.SetEventBinding(AccessEventKind.AfterUpdate, new string('X', 128), "GroupChoice1");
            form.SetEventBinding(AccessEventKind.Click, "InertCombo", "GroupChoice1");
            report.SetEventBinding(AccessEventKind.Close, "InertClose");
            report.SetEventBinding(AccessEventKind.Click, "InertReportLabel", "Label0");
            using var input = new MemoryStream(Save(document));
            using var copy = AccessDocument.Load(input);
            var savedForm = copy.Forms["BoundForm1"];
            var savedReport = copy.Reports["BoundReport"];
            Assert.Equal("=Len(\"Żółć\")", Assert.Single(savedForm.Definition!.EventBindings).Expression);
            var controls = savedForm.Definition.Children.Single(n => n.Name == "Detail").Children;
            var combo = controls.Single(n => n.Name == "GroupChoice1");
            Assert.Equal("Table/Query", combo.RowSourceType);
            Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
            Assert.Equal("GroupId", combo.ControlSource);
            Assert.Equal("InertCombo", combo.EventBindings.Single(e => e.Kind == AccessEventKind.Click).Expression);
            Assert.Equal(new string('X', 128), combo.EventBindings.Single(e => e.Kind == AccessEventKind.AfterUpdate).Expression);
            Assert.Equal("InertText", Assert.Single(controls.Single(n => n.Name == "DisplayName1").EventBindings).Expression);
            Assert.Equal("InertLabel", Assert.Single(controls.Single(n => n.Name == "Title1").EventBindings).Expression);
            Assert.Equal("InertClose", Assert.Single(savedReport.Definition!.EventBindings).Expression);
            var label = savedReport.Definition.Children.Single(n => n.Name == "Detail").Children.Single();
            Assert.Equal("InertReportLabel", Assert.Single(label.EventBindings).Expression);
            Assert.Throws<NotSupportedException>(() => savedReport.SetCaption("Blocked"));
            savedReport.SetEventBinding(AccessEventKind.Close, null);
            savedReport.SetEventBinding(AccessEventKind.Click, null, "Label0");
            savedForm.SetEventBinding(AccessEventKind.Open, null);
            savedForm.SetEventBinding(AccessEventKind.Click, null, "Title1");
            savedForm.SetEventBinding(AccessEventKind.AfterUpdate, null, "DisplayName1");
            savedForm.SetEventBinding(AccessEventKind.Click, null, "GroupChoice1");
            savedForm.SetEventBinding(AccessEventKind.AfterUpdate, null, "GroupChoice1");
            Assert.Equal(original.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
            savedForm.SetCaption("Directory");
            Assert.Equal("Directory", savedForm.Definition.Caption);
        }

        [Fact]
        public void EventCapabilityRequiresMutableDecodedApplication() {
            const string operation = "application.events.write";
            using AccessDocument modeled = AccessDocument.Create();
            using AccessDocument readOnly = AccessDocument.Load(Fixture("designer-ace12.accdb"), new AccessLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
            using AccessDocument undecoded = AccessDocument.Load(Fixture("designer-ace12.accdb"), new AccessLoadOptions { DecodeApplicationObjects = false });
            using AccessDocument headerOnly = AccessDocument.Load(Fixture("designer-ace12.accdb"), new AccessLoadOptions { DecodeCatalog = false });
            using AccessDocument jet = AccessDocument.Load(Fixture("designer-jet4.mdb"));
            foreach (AccessDocument document in new[] { modeled, readOnly, undecoded, headerOnly })
                Assert.False(document.Capabilities.Single(x => x.Operation == operation).IsSupported);
            using AccessDocument ace = AccessDocument.Load(Fixture("designer-ace12.accdb"));
            Assert.True(jet.Capabilities.Single(x => x.Operation == operation).IsSupported);
            Assert.True(ace.Capabilities.Single(x => x.Operation == operation).IsSupported);
            ace.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Open, "=Len(\"inert\")");
        }

        [Theory]
        [InlineData("DisplayName1", AccessEventKind.Click, 242U)]
        [InlineData("DisplayName1", AccessEventKind.AfterUpdate, 227U)]
        [InlineData("GroupChoice1", AccessEventKind.Click, 243U)]
        public void ControlEventsUseNativePerControlIdentityAndPreserveUnrelatedProperties(string name, AccessEventKind eventKind, uint id) {
            using AccessDocument document = AccessDocument.Load(Fixture("designer-ace12.accdb"));
            AccessDesigner host = document.Forms["BoundForm1"];
            AccessDesignerNode original = Nodes(host.Definition!).Single(x => x.Name == name);
            ushort code = eventKind == AccessEventKind.Click ? (ushort)126 : (ushort)86;
            var unchanged = original.Properties.Where(x => x.NativeCode != code).ToArray();
            host.SetEventBinding(eventKind, "=Len(\"inert-control\")", name);
            using AccessDocument saved = AccessDocument.Load(new MemoryStream(Save(document)));
            AccessDesignerNode node = Nodes(saved.Forms["BoundForm1"].Definition!).Single(x => x.Name == name);
            Assert.Equal(id, Assert.Single(node.Properties, x => x.NativeCode == code).NativeId);
            foreach (var property in unchanged) {
                AccessDesignerProperty retained = Assert.Single(node.Properties, x => x.NativeId == property.NativeId);
                Assert.Equal(property.Payload.GetBytes(), retained.Payload.GetBytes()); Assert.Equal(property.NativeCode, retained.NativeCode);
            }
            host.SetEventBinding(eventKind, "=Len(\"updated-control\")", name); host.SetEventBinding(eventKind, null, name);
            Assert.DoesNotContain(Nodes(host.Definition!).Single(x => x.Name == name).Properties, x => x.NativeCode == code);
        }

        [Fact]
        public void CodeBehindHonorsConfiguredReadAndWriteLimitsWithoutMutationOnRejection() {
            using AccessDocument document = AccessDocument.Load(Fixture("designer-ace12.accdb")); byte[] before = Save(document);
            AccessDesigner host = document.Forms["BoundForm1"];
            Assert.Throws<ArgumentOutOfRangeException>(() => host.CodeBehind("Public Const Inert As Long = 1\r\n", new OfficeVbaWriteOptions { MaximumExpandedBytes = 0 }));
            Assert.Throws<InvalidDataException>(() => host.CodeBehind("Public Const Inert As Long = 1\r\n", new OfficeVbaWriteOptions { MaximumExpandedBytes = 1 }));
            Assert.Throws<InvalidDataException>(() => host.CodeBehind("Public Const Inert As Long = 1\r\n", new OfficeVbaWriteOptions { MaximumProjectBytes = 1 }));
            Assert.Equal(before, Save(document)); Assert.False(document.IsModified);
            Assert.Same(host, host.CodeBehind("Public Const Inert As Long = 2\r\n", new OfficeVbaWriteOptions { MaximumExpandedBytes = 128 * 1024, MaximumProjectBytes = 128 * 1024 }));
            Assert.Contains("Inert As Long = 2", document.GetVbaProject().GetModule("Form_BoundForm1").Source);
        }

        [Theory]
        [InlineData("designer-jet4.mdb")]
        [InlineData("designer-ace12.accdb")]
        public void NewFormAndReportCodeBehindPreservesDesignerAndOrdinaryCatalog(string file) {
            using AccessDocument document = AccessDocument.Load(Fixture(file));
            var original = document.ApplicationStreams.ToDictionary(x => x.Path, x => x.Payload.GetBytes());
            int? moduleId = document.Catalog.Single(x => x.NativeType == -32761).NativeId;
            document.Forms["BoundForm1"].CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\n 'inert marker 61\r\nEnd Sub\r\n");
            document.Reports["BoundReport"].CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\n 'inert marker 62\r\nEnd Sub\r\n");
            OfficeVbaProject first = document.GetVbaProject(); string identity = first.GetModule("Form_BoundForm1").Source;
            document.Forms["BoundForm1"].CodeBehind("Public Const UpdatedSource As Long = 63\r\n");
            using AccessDocument saved = AccessDocument.Load(new MemoryStream(Save(document)));
            OfficeVbaProject project = saved.GetVbaProject();
            Assert.Equal(OfficeVbaModuleKind.Document, project.GetModule("Form_BoundForm1").Kind);
            Assert.Contains("UpdatedSource As Long = 63", project.GetModule("Form_BoundForm1").Source);
            Assert.Equal(identity.Split('\n').Single(x => x.Contains("VB_Base")), project.GetModule("Form_BoundForm1").Source.Split('\n').Single(x => x.Contains("VB_Base")));
            Assert.Contains("inert marker 62", project.GetModule("Report_BoundReport").Source);
            Assert.Equal(moduleId, Assert.Single(saved.Catalog, x => x.NativeType == -32761).NativeId);
            foreach (var stream in original.Where(x => !x.Key.StartsWith("VBA/") && x.Key != "Forms/0/PropData" && x.Key != "Reports/0/PropData"))
                Assert.Equal(stream.Value, saved.ApplicationStreams.Single(x => x.Path == stream.Key).Payload.GetBytes());
            Assert.Equal(1, document.Forms["BoundForm1"].Streams.Single(x => x.Path.EndsWith("PropData")).Payload.GetBytes()[9]);
            Assert.All(document.Forms["BoundForm1"].Diagnostics, x => Assert.Equal(document.Forms["BoundForm1"].Id, x.ObjectId));
        }

        [Theory]
        [InlineData("designer-jet4.mdb")]
        [InlineData("designer-ace12.accdb")]
        public void CodeBehindRollbackRestoresHostViewsAndExactDatabase(string file) {
            using AccessDocument document = AccessDocument.Load(Fixture(file)); byte[] before = Save(document);
            AccessDesigner host = document.Forms["BoundForm1"]; var streams = host.Streams; var definition = host.Definition;
            using (document.BeginUpdate()) host.CodeBehind("Public Const Rollback As Long = 64\r\n");
            Assert.Same(streams, host.Streams); Assert.Same(definition, host.Definition); Assert.Equal(before, Save(document));
            Assert.Empty(document.ChangeJournal); Assert.DoesNotContain(document.GetVbaProject().Modules, x => x.Name == "Form_BoundForm1");
            host.CodeBehind("Public Const Accepted As Long = 65\r\n");
            Assert.Contains("Accepted As Long = 65", document.GetVbaProject().GetModule("Form_BoundForm1").Source);
        }

        [Theory]
        [InlineData("designer-jet4.mdb")]
        [InlineData("designer-ace12.accdb")]
        public void BindProcedureChecksTheCurrentClassBeforeReplacingAnEvent(string file) {
            using var db = AccessDocument.Load(Fixture(file));
            var form = db.Forms["BoundForm1"];
            form.SetEventBinding(AccessEventKind.Open, "=Len(\"Keep\")");
            form.CodeBehind("Private Sub Form_Open(Cancel As Long)\r\nEnd Sub\r\n");
            var before = Save(db);
            Assert.Throws<InvalidOperationException>(() => form.BindProcedure(AccessEventKind.Open));
            Assert.Throws<InvalidOperationException>(() => form.BindProcedure(AccessEventKind.Click, "Title1"));
            Assert.Equal(before, Save(db));

            const string open = "Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n";
            foreach (var parameter in new[] { "ByVal Cancel As Integer", "ByRef ByRef Cancel As Integer",
                "ByRefCancel As Integer", "ByRef Cancel As Long", "Optional Cancel As Integer" }) {
                form.CodeBehind(open.Replace("Cancel As Integer", parameter));
                var unchanged = Save(db);
                Assert.Throws<InvalidOperationException>(() => form.BindProcedure(AccessEventKind.Open));
                Assert.Equal(unchanged, Save(db));
            }
            form.CodeBehind(open + "Private Sub FORM_Open()\r\nEnd Sub\r\n");
            var duplicate = Save(db);
            Assert.Throws<NotSupportedException>(() => form.BindProcedure(AccessEventKind.Open));
            Assert.Equal(duplicate, Save(db));

            using (db.BeginUpdate()) {
                form.CodeBehind(open);
                form.BindProcedure(AccessEventKind.Open);
                Assert.Contains(form.Definition!.EventBindings, e => e.Expression == "[Event Procedure]");
            }
            Assert.Equal(duplicate, Save(db));
            Assert.Throws<NotSupportedException>(() => form.BindProcedure(AccessEventKind.Open));

            form.CodeBehind(open.Replace("Cancel As Integer", "ByRef Cancel As Integer") + "Private Sub Title1_Click()\r\nEnd Sub\r\n");
            var source = db.GetVbaProject().GetModule("Form_BoundForm1").Source;
            form.BindProcedure(AccessEventKind.Open);
            form.BindProcedure(AccessEventKind.Click, "title1");
            using var copy = AccessDocument.Load(new MemoryStream(Save(db)));
            var root = copy.Forms["BoundForm1"].Definition!;
            Assert.Equal("[Event Procedure]", Assert.Single(root.EventBindings, e => e.Name == "Open").Expression);
            var label = Nodes(root).Single(n => n.Name == "Title1");
            Assert.Equal("[Event Procedure]", Assert.Single(label.EventBindings, e => e.Name == "Click").Expression);
            Assert.Equal(source, copy.GetVbaProject().GetModule("Form_BoundForm1").Source);
        }

        [Fact]
        public void EventInsertReplaceAndClearPreservesOtherDesignerPropertiesAndVbaBytes() {
            using AccessDocument document = AccessDocument.Load(Fixture("designer-ace12.accdb"));
            document.Forms["BoundForm1"].CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            var vba = document.ApplicationStreams.Where(x => x.Path.StartsWith("VBA/")).ToDictionary(x => x.Path, x => x.Payload.GetBytes());
            AccessDesignerNode original = document.Forms["BoundForm1"].Definition!;
            document.Forms["BoundForm1"].BindProcedure(AccessEventKind.Open);
            document.Forms["BoundForm1"].SetEventBinding(AccessEventKind.AfterUpdate, "=Len(\"inert\")", "GroupChoice1");
            document.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Click, "=Len(\"replace\")", "Title1");
            byte[] set = Save(document); long revision = document.Revision;
            document.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Click, "=Len(\"replace\")", "Title1");
            Assert.Equal(revision, document.Revision); Assert.Equal(set, Save(document));
            using AccessDocument saved = AccessDocument.Load(new MemoryStream(set));
            AccessDesignerNode updated = saved.Forms["BoundForm1"].Definition!;
            Assert.Equal("[Event Procedure]", Assert.Single(updated.EventBindings, x => x.Name == "Open").Expression);
            Assert.Equal("=Len(\"inert\")", Assert.Single(Nodes(updated).Single(x => x.Name == "GroupChoice1").EventBindings).Expression);
            foreach (AccessDesignerNode before in Nodes(original)) {
                AccessDesignerNode after = Nodes(updated).Single(x => x.Name == before.Name && x.NativeKind == before.NativeKind);
                foreach (AccessDesignerProperty property in before.Properties.Where(x => x.NativeCode != 77 && x.NativeCode != 86 && x.NativeCode != 126 && !(before.Name == "Title1" && x.NativeCode == 491)))
                    Assert.Equal(property.Payload.GetBytes(), after.Properties.Single(x => x.NativeId == property.NativeId).Payload.GetBytes());
            }
            foreach (var stream in vba) Assert.Equal(stream.Value, saved.ApplicationStreams.Single(x => x.Path == stream.Key).Payload.GetBytes());
            AccessDesignerNode label = Nodes(updated).Single(x => x.Name == "Title1");
            Assert.DoesNotContain(label.Properties, x => x.NativeCode == 491);
            Assert.Null(Assert.Single(label.EventBindings).NativeEmbeddedMacro);
            document.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Open, null);
            using AccessDocument cleared = AccessDocument.Load(new MemoryStream(Save(document)));
            Assert.DoesNotContain(cleared.Forms["BoundForm1"].Definition!.EventBindings, x => x.Name == "Open");
        }

        [Fact]
        public void DesignerOnlyBindingDoesNotCreateVbaOrCodeBehindAndRollbackRestoresViews() {
            using AccessDocument document = AccessDocument.Load(Fixture("designer-ace12.accdb")); byte[] before = Save(document);
            AccessDesigner host = document.Forms["BoundForm2"]; var streams = host.Streams; var definition = host.Definition;
            using (document.BeginUpdate()) host.SetEventBinding(AccessEventKind.Click, "=Len(\"inert\")", "Title2");
            Assert.Equal(before, Save(document)); Assert.Same(streams, host.Streams); Assert.Same(definition, host.Definition);
            host.SetEventBinding(AccessEventKind.Click, "=Len(\"inert\")", "Title2");
            Assert.Single(document.GetVbaProject().Modules); Assert.Equal(0, host.Streams.Single(x => x.Path.EndsWith("PropData")).Payload.GetBytes()[9]);
        }

        [Fact]
        public void InvalidBindingsRejectWithoutChangingNativeBytes() {
            using AccessDocument document = AccessDocument.Load(Fixture("designer-ace12.accdb")); byte[] before = Save(document);
            AccessDesigner host = document.Forms["BoundForm1"];
            Assert.Throws<InvalidOperationException>(() => host.SetEventBinding(AccessEventKind.Open, "[Event Procedure]"));
            Assert.Throws<ArgumentException>(() => host.SetEventBinding(AccessEventKind.Click, "expression", "MissingControl"));
            Assert.Throws<NotSupportedException>(() => host.SetEventBinding(AccessEventKind.Click, "expression", "Detail"));
            Assert.Throws<NotSupportedException>(() => host.SetEventBinding(AccessEventKind.Click, "[Embedded Macro]", "Title1"));
            Assert.Throws<ArgumentException>(() => host.SetEventBinding(AccessEventKind.Open, "expression\0"));
            Assert.Throws<System.Text.EncoderFallbackException>(() => host.SetEventBinding(AccessEventKind.Open, "\ud800"));
            Assert.Throws<ArgumentOutOfRangeException>(() => host.SetEventBinding(AccessEventKind.Open, "expression", options: new OfficeVbaWriteOptions { MaximumProjectBytes = 0 }));
            Assert.Equal(before, Save(document)); Assert.False(document.IsModified);
            using AccessDocument jet = AccessDocument.Load(Fixture("designer-jet4.mdb")); byte[] jetBefore = Save(jet);
            Assert.Throws<NotSupportedException>(() => jet.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Unload, "expression"));
            Assert.Throws<NotSupportedException>(() => jet.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Change, "expression", "GroupChoice1"));
            Assert.Throws<InvalidOperationException>(() => jet.Forms["BoundForm1"].SetEventBinding(AccessEventKind.Open, "[Event Procedure]"));
            Assert.Equal(jetBefore, Save(jet));
        }

        [Fact]
        public void EventOnlyApplicationCanReceiveItsFirstCodeBehindWithoutAnOrdinaryModule() {
            string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "CodeBehind", "empty-designer-ace12.accdb");
            using AccessDocument document = AccessDocument.Load(path);
            Assert.Empty(document.VbaProject.Modules);
            var originalVba = document.ApplicationStreams.Where(x => x.Path.StartsWith("VBA/")).ToDictionary(x => x.Path, x => x.Payload.GetBytes());
            document.Forms["EventForm"].SetEventBinding(AccessEventKind.Click, "=Len(\"inert\")", "EventLabel");
            Assert.Empty(document.VbaProject.Modules);
            Assert.Equal(originalVba.Count, document.ApplicationStreams.Count(x => x.Path.StartsWith("VBA/")));
            foreach (var stream in originalVba) Assert.Equal(stream.Value, document.ApplicationStreams.Single(x => x.Path == stream.Key).Payload.GetBytes());
            document.Forms["EventForm"].CodeBehind("Private Sub EventLabel_Click()\r\n 'inert marker 71\r\nEnd Sub\r\n");
            document.Forms["EventForm"].SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "EventLabel");
            using AccessDocument saved = AccessDocument.Load(new MemoryStream(Save(document)));
            Assert.Equal("Form_EventForm", Assert.Single(saved.GetVbaProject().Modules).Name);
            Assert.DoesNotContain(saved.Catalog, x => x.NativeType == -32761);
            Assert.Equal("[Event Procedure]", Assert.Single(Nodes(saved.Forms["EventForm"].Definition!).Single(x => x.Name == "EventLabel").EventBindings).Expression);
            saved.Forms["EventForm"].CodeBehind("Public Const ReopenedEdit As Long = 72\r\n");
            Assert.Contains("ReopenedEdit", saved.GetVbaProject().GetModule("Form_EventForm").Source);
        }
    }
}

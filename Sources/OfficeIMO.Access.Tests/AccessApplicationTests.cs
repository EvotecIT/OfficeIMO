using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessApplicationTests {
        [Fact]
        public void ApplicationEditsHonorCreateAndLoadRecoveryLimits() {
            using var limited = AccessDocument.Create(new AccessCreateOptions { MaxRecoveryBytes = 1 });
            limited.Tables.Add("Items").Columns.Add("ItemId", AccessDataType.Int32);
            Assert.Equal("MaxRecoveryBytes", Assert.Throws<OfficeLimitExceededException>(() => limited.Macros.Add("Halt", AccessMacroAction.StopMacro)).LimitName);
            Assert.Equal("MaxRecoveryBytes", Assert.Throws<OfficeLimitExceededException>(() => limited.Forms.Add("Entry", new AccessDesign("Entry").Label("Caption", "Sample", 0, 0, 500, 300))).LimitName);
            Assert.Empty(limited.Macros);
            // The refused edit leaves a relational model that can still change and save.
            limited.Tables["Items"].Columns.Add("Name", AccessDataType.ShortText, 50);
            using var bytes = new MemoryStream();
            limited.Save(bytes);
            foreach (int budget in new[] { checked((int)bytes.Length * 2), 128 * 1024 * 1024 }) {
                bytes.Position = 0;
                using var loaded = AccessDocument.Load(bytes, new AccessLoadOptions { MaxRecoveryBytes = budget });
                if (budget < 128 * 1024 * 1024) {
                    Assert.Equal("MaxRecoveryBytes", Assert.Throws<OfficeLimitExceededException>(() => loaded.Macros.Add("Halt", AccessMacroAction.StopMacro)).LimitName);
                    Assert.Empty(loaded.Macros);
                } else {
                    loaded.Macros.Add("Halt", AccessMacroAction.StopMacro);
                    Assert.Single(loaded.Macros);
                }
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void FirstDesignerOverTheRecoveryLimitLeavesTheModelEditable(bool report) {
            byte[] empty;
            using (var probe = NewModel(128 * 1024 * 1024)) {
                probe.Macros.Add("Halt", AccessMacroAction.StopMacro);
                empty = probe.ToBytes();
            }
            // Enough for the small macro above, but not for a layout with many controls.
            using var model = NewModel(checked(3 * empty.Length + 64 * 1024));
            var layout = new AccessDesign("Large", OfficeLength.Points(400), OfficeLength.Points(400));
            for (int i = 0; i < 500; i++) layout.Label("Caption" + i, new string('x', 200), 0, 0, 500, 300);
            Assert.Equal("MaxRecoveryBytes", Assert.Throws<OfficeLimitExceededException>(() => { if (report) model.Reports.Add("Large", layout); else model.Forms.Add("Large", layout); }).LimitName);

            model.Tables["Items"].AppendRow(new AccessRowValues { ["ItemId"] = 2 });
            model.Macros.Add("Halt", AccessMacroAction.StopMacro);
            using var saved = AccessDocument.Load(new MemoryStream(model.ToBytes()));
            Assert.Equal(2, saved.Tables["Items"].RowCount);
            Assert.Empty(saved.Forms);
            Assert.Empty(saved.Reports);

            static AccessDocument NewModel(int budget) {
                var document = AccessDocument.Create(new AccessCreateOptions { MaxRecoveryBytes = budget });
                document.Tables.Add("Items").Columns.Add("ItemId", AccessDataType.Int32);
                document.Tables["Items"].AppendRow(new AccessRowValues { ["ItemId"] = 1 });
                return document;
            }
        }

        [Fact]
        public void MissingCalculationInputLeavesTableBindingIntact() {
            using var model = AccessDocument.Create();
            var items = model.Tables.Add("Items");
            var id = items.Columns.Add("ItemId", AccessDataType.Int32);
            items.Columns.Add("Amount", AccessDataType.Currency);
            model.Queries.Add("Identifiers", new AccessSelect(id));
            var design = new AccessDesign("Items").Bind(items)
                .CalculatedTextBox("Price", AccessExpression.Parse("=[Amount]"), 0, 0, 1500, 360);
            Assert.Throws<ArgumentException>(() => design.Bind(model.Queries["Identifiers"]));
            var report = model.Reports.Add("Listing", design);
            Assert.Equal(AccessDataType.Currency, report.PrepareReport().RequiredFields["Amount"]);
        }

        [Fact]
        public void DesignerRecordLimitPreservesTheLastEditableForm() {
            using var created = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb });
            created.Tables.Add("Items").Columns.Add("ItemId", AccessDataType.Int32);
            using var file = new MemoryStream();
            created.Save(file);
            file.Position = 0;
            using var model = AccessDocument.Load(file, new AccessLoadOptions { MaxCatalogObjects = 4096 });
            var design = new AccessDesign("Example");
            for (int i = 0; i < 511; i++) design.Label("Caption" + i, "Sample", 0, 0, 500, 300);
            var form = model.Forms.Add("Example", design);
            Assert.Throws<InvalidDataException>(() => form.SetEventBinding(AccessEventKind.Click, "=1", "Caption0"));
            Assert.Throws<InvalidDataException>(() => form.EditLayout(layout => layout.Label("Extra", "More", 0, 0, 500, 300)));
            form.Caption = "Still editable";
            Assert.Equal("Still editable", form.Definition!.Caption);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void CalculatedParameterSelectBindsTheCalculatedOutput(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = model.Tables.Add("Items");
            items.Columns.Add("ItemId", AccessDataType.Int32);
            items.Columns.Add("Title", AccessDataType.ShortText);
            using var file = new MemoryStream();
            model.Save(file);
            file.Position = 0;
            using var database = AccessDocument.Load(file);
            var fields = database.Tables["Items"].Columns;
            var query = database.Queries.Add("Listing", new AccessSelect(fields["Title"])
                .As(fields["Title"], "UpperTitle", AccessExpression.Parse("=UCase([Title])"))
                .WhereEqual(fields["ItemId"], "SelectedId"));
            using var saved = new MemoryStream();
            database.Save(saved);
            saved.Position = 0;
            using var reopened = AccessDocument.Load(saved);
            var design = new AccessDesign("Items").Bind(reopened.Queries[query.Name])
                .TextBox("TitleBox", "UpperTitle", 0, 0, 1800, 360);
            Assert.True(reopened.Forms.Add("Entry", design).HasDefinition);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void CalculatedControlsRetainSourcesAndResolveFieldsWithoutEvaluation(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = model.Tables.Add("Items");
            items.Columns.Add("Batch", AccessDataType.Int32);
            items.Columns.Add("Units", AccessDataType.Int32);
            var table = model.Tables["Items"];
            var doubled = AccessExpression.Parse("=[Units]*2");
            var total = AccessExpression.Parse("=Sum([Units])");
            var layout = new AccessDesign("Items").CalculatedTextBox("Doubled", doubled, 0, 0, 900, 360);
            Assert.Throws<InvalidOperationException>(() => model.Forms.Add("Inventory", layout));
            Assert.Throws<NotSupportedException>(() => layout.CalculatedTextBox("WrongScope", total, 0, 0, 900, 360));
            Assert.Throws<ArgumentException>(() => model.Forms.Add("Inventory", new AccessDesign("Invalid").Bind(table)
                .CalculatedTextBox("Unknown", AccessExpression.Parse("=[Missing]"), 0, 0, 900, 360)));
            model.Forms.Add("Inventory", layout.Bind(table));
            layout.GroupBy(table.Columns["Batch"], 480, 480)
                .CalculatedTextBox("Total", total, 0, 0, 900, 360, AccessSection.GroupFooter);
            model.Reports.Add("Summary", layout);
            using var stream = new MemoryStream();
            model.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var form = reopened.Forms["Inventory"];
            var report = reopened.Reports["Summary"];
            Assert.Equal(doubled.Source, Assert.Single(Assert.Single(form.Definition!.Children).Children).ControlSource);
            var footer = report.Definition!.Children.Single(n => n.Name == "GroupFooter1");
            Assert.Equal(total.Source, Assert.Single(footer.Children).ControlSource);
            var references = reopened.Dependencies.Where(d => d.Kind == "expression-field").ToArray();
            Assert.Equal(3, references.Length);
            Assert.All(references, d => Assert.Equal(reopened.Tables["Items"].Columns["Units"].Id, d.TargetObjectId));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AddingAFormToARelationalDatabaseKeepsItsTablesAndQueries(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var items = model.Tables.Add("Items");
            var id = items.Columns.Add("Id", AccessDataType.Int32);
            model.Queries.Add("ById", new AccessSelect(id).WhereEqual(id, "MatchId"));
            using var source = new MemoryStream();
            model.Save(source);
            byte[] original = source.ToArray();
            source.Position = 0;
            using var loaded = AccessDocument.Load(source);
            Assert.True(loaded.Capabilities.Single(c => c.Operation == "application.create").IsSupported);
            loaded.Forms.Add("Editor", new AccessDesign("Items")
                .TextBox("ItemId", loaded.Tables["Items"].Columns["Id"], 100, 100, 900, 360));
            using var output = new MemoryStream();
            loaded.Save(output);
            output.Position = 0;
            using var reopened = AccessDocument.Load(output);
            Assert.Equal("Editor", Assert.Single(reopened.Forms).Name);
            Assert.Equal(loaded.Queries["ById"].Sql, reopened.Queries["ById"].Sql);
            Assert.All(loaded.Catalog, entry => Assert.Equal(entry.NativeId, reopened.Catalog[entry.Name].NativeId));
            Assert.NotEmpty(loaded.ApplicationStreams);
            Assert.Equal(2, reopened.Queries.Count + reopened.Forms.Count);
            Assert.Equal(original, source.ToArray());
            source.Position = 0;
            using var partial = AccessDocument.Load(source, new AccessLoadOptions { TableNames = new[] { "Items" } });
            Assert.False(partial.Capabilities.Single(c => c.Operation == "application.create").IsSupported);
            Assert.Throws<NotSupportedException>(() => partial.Forms.Add("Editor", new AccessDesign("Items")));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void TheFirstFormKeepsTheModelObjectsOfANewDatabase(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format, DatabaseTitle = "Inventory" });
            var items = model.Tables.Add("Items");
            var id = items.Columns.Add("Id", AccessDataType.Int32);
            model.Queries.Add("ById", new AccessSelect(id).WhereEqual(id, "MatchId"));
            var query = model.Queries["ById"];
            using (model.BeginUpdate()) {
                model.Tables.Add("Draft").Columns.Add("Id", AccessDataType.Int32);
                Assert.Throws<InvalidOperationException>(() => model.Macros.Add("Stop", AccessMacroAction.StopMacro));
            }
            var field = id;
            Assert.Null(model.Inspection);
            model.Forms.Add("Inventory", new AccessDesign("Items", 7200, 1440)
                .TextBox("ItemId", field, 100, 120, 1100, 360));
            Assert.Same(items, model.Tables["Items"]);
            Assert.Same(id, items.Columns["Id"]);
            Assert.Same(query, model.Queries["ById"]);
            Assert.Contains("MatchId", query.Sql);
            var grouped = new AccessDesign("Items by ID");
            Assert.Throws<InvalidOperationException>(() => grouped.Label("Title", "Item", 20, 20, 900, 260, AccessSection.GroupHeader));
            grouped.GroupBy(field, 480)
                .TextBox("Number", field, 20, 20, 900, 260, AccessSection.GroupHeader)
                .Label("Title", "Item", 20, 640, 900, 260);
            Assert.Throws<ArgumentOutOfRangeException>(() => grouped.Label("Outside", "Item", 20, 640, 900, 260, AccessSection.GroupHeader));
            Assert.Throws<ArgumentException>(() => grouped.Label("Number", "Duplicate", 20, 20, 900, 260));
            Assert.Throws<ArgumentException>(() => model.Forms.Add("Invalid", grouped));
            Assert.Throws<InvalidOperationException>(() => grouped.GroupBy(field, 240));
            Assert.Throws<InvalidOperationException>(() => grouped.Label("End", "End", 0, 0, 100, 100, AccessSection.GroupFooter));
            var report = model.Reports.Add("ByItem", grouped);
            Assert.Throws<KeyNotFoundException>(() => report.Sections[AccessSection.GroupFooter].Height = Twips(420));
            Assert.Throws<KeyNotFoundException>(() => model.Forms["Inventory"].Sections[AccessSection.GroupHeader].Height = Twips(500));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Width = Twips(919));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Sections[AccessSection.Detail].Height = Twips(899));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Sections[AccessSection.GroupHeader].Height = Twips(279));
            var before = report.Definition;
            using (model.BeginUpdate()) {
                report.Width = Twips(1200);
                report.Sections[AccessSection.Detail].Height = Twips(900);
                Assert.Equal(1200, report.Definition!.WidthTwips);
            }
            Assert.Same(before, report.Definition);
            report.Width = Twips(920);
            report.Sections[AccessSection.GroupHeader].Height = Twips(280);
            report.Sections[AccessSection.Detail].Height = Twips(900);
            model.Macros.Add("Review", AccessMacroAction.StopMacro);
            using var stream = new MemoryStream();
            model.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            Assert.Equal(format, reopened.Format);
            Assert.Equal("Inventory", reopened.Properties["AppTitle"]);
            Assert.Equal("ById", Assert.Single(reopened.Queries).Name);
            var sections = reopened.Reports["ByItem"].Definition!.Children;
            Assert.Equal("Id", sections.Single(n => n.GroupSource != null).GroupSource);
            var header = sections.Single(n => n.Name == "GroupHeader0");
            Assert.Equal(920, reopened.Reports["ByItem"].Definition!.WidthTwips);
            Assert.Equal(280, header.HeightTwips);
            Assert.Equal(900, sections.Single(n => n.Name == "Detail").HeightTwips);
            Assert.Equal("Id", Assert.Single(header.Children).ControlSource);
            Assert.Equal("Title", Assert.Single(sections.Single(n => n.Name == "Detail").Children).Name);
            Assert.Contains(reopened.Dependencies, d => d.Kind == "group-source" && d.TargetObjectId == reopened.Tables["Items"].Columns["Id"].Id);
            Assert.Equal("Id", reopened.Forms["Inventory"].Definition!.Children.Single().Children.Single().ControlSource);
            Assert.Single(reopened.Macros["Review"].Definition!.Actions, AccessMacroAction.StopMacro);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReportGroupFooterKeepsItsOwnControlsAndRollsBackEdits(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            model.Tables.Add("Items").Columns.Add("GroupId", AccessDataType.Int32);
            var field = model.Tables["Items"].Columns["GroupId"];
            var design = new AccessDesign("Groups");
            Assert.Throws<ArgumentOutOfRangeException>(() => design.GroupBy(field, 480, 0));
            design.GroupBy(field, 480, 320)
                .Label("Title", "Group", 0, 0, 1000, 400, AccessSection.GroupHeader)
                .Label("EndNote", "End", 40, 20, 900, 300, AccessSection.GroupFooter);
            var report = model.Reports.Add("Groups", design);
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Sections[AccessSection.GroupFooter].Height = Twips(319));
            using (model.BeginUpdate()) {
                report.Sections[AccessSection.GroupFooter].Height = Twips(600);
                report.Controls["EndNote"].Caption = "Discard";
            }
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Controls["EndNote"].Bounds = Bounds(40, 21, 900, 300));
            report.Sections[AccessSection.GroupFooter].Height = Twips(400);
            report.Controls["EndNote"].Bounds = Bounds(40, 60, 900, 310);
            using var stream = new MemoryStream();
            model.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var sections = reopened.Reports["Groups"].Definition!.Children;
            var footer = sections.Single(n => n.Name == "GroupFooter1");
            Assert.Equal(400, footer.HeightTwips);
            Assert.Equal("End", Assert.Single(footer.Children).Caption);
            Assert.Equal(60, Assert.Single(footer.Children).TopTwips);
            Assert.Equal(480, sections.Single(n => n.Name == "GroupHeader0").HeightTwips);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ReportPageSectionsRetainTheirOwnBoundsAndLabels(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var field = model.Tables.Add("Items").Columns.Add("Id", AccessDataType.Int32);
            var design = new AccessDesign("Items").PageSections(500, 300)
                .Label("Title", "Summary", 40, 100, 1000, 400, AccessSection.PageHeader)
                .Label("Notice", "Internal", 80, 10, 800, 200, AccessSection.PageFooter);
            Assert.Throws<ArgumentException>(() => model.Forms.Add("Invalid", design));
            Assert.Throws<NotSupportedException>(() => design.TextBox("Field", field, 0, 0, 40, 40, AccessSection.PageHeader));
            Assert.Throws<ArgumentException>(() => model.Reports.Add("Invalid",
                new AccessDesign("Test").Label("PageFooterSection", "Conflict", 0, 0, 100, 100).PageSections(100, 100)));
            var report = model.Reports.Add("Summary", design);
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Width = Twips(1039));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Sections[AccessSection.PageHeader].Height = Twips(499));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Controls["Notice"].Bounds = Bounds(0, 101, 800, 200));
            report.Sections[AccessSection.PageFooter].Height = Twips(420);
            report.Controls["Notice"].Bounds = Bounds(0, 220, 800, 200);
            report.Controls["Notice"].Caption = "Private";
            using var stream = new MemoryStream();
            model.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var sections = reopened.Reports["Summary"].Definition!.Children;
            Assert.Equal("Summary", Assert.Single(sections.Single(n => n.Name == "PageHeaderSection").Children).Caption);
            var footer = sections.Single(n => n.Name == "PageFooterSection");
            Assert.Equal(420, footer.HeightTwips);
            var notice = Assert.Single(footer.Children);
            Assert.Equal(220, notice.TopTwips);
            Assert.Equal("Private", notice.Caption);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb", "copy.accdb")]
        [InlineData("Application/objects-ace12.accdb", "copy.mdb")]
        public void ConversionReportsIndependentApplicationBlockersEvenWithLossAllowed(string file, string destination) {
            using var document = AccessDocument.Load(Fixture(file));
            var report = document.AssessSave(destination, new AccessSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.Throws<AccessOperationNotSupportedException>(report.ThrowIfLoss);
            Assert.NotEqual(AccessOperationStatus.Supported, report.Status);
            Assert.Contains(report.Diagnostics, d => d.Code == "access.conversion.blocked.form" && d.Location == document.Forms["FixtureForm"].Id.ToString());
            Assert.Contains(report.Diagnostics, d => d.Code == "access.conversion.blocked.report" && d.Location == document.Reports.Single().Id.ToString());
            foreach (var host in document.Forms.Concat(document.Reports))
                foreach (string feature in new[] { "designer-theme", "section-auto-height", "section-alternate-color" }) {
                    var finding = Assert.Single(report.Diagnostics, d => d.Code == "access.conversion.blocked." + feature && d.Location == host.Id.ToString());
                    Assert.Equal(OfficeConversionLossKind.Unassessed, finding.LossKind);
                }
            Assert.Contains(report.Diagnostics, d => d.Code == "access.conversion.blocked.macro" && d.Location == document.Macros["FixtureMacro"].Id.ToString());
            Assert.Contains(report.Diagnostics, d => d.Code == "access.conversion.blocked.vba");
        }

        [Theory]
        [InlineData(126, "attachment-control")]
        [InlineData(127, "empty-cell")]
        [InlineData(128, "web-browser")]
        [InlineData(129, "navigation-control")]
        [InlineData(130, "navigation-control")]
        [InlineData(133, "modern-chart")]
        [InlineData(134, "edge-browser")]
        public void ConversionIdentifiesPersistedControlAndSplitViewWithoutChangingTheDesigner(int kind, string feature) {
            var bytes = File.ReadAllBytes(Fixture("Designer/designer-ace12.accdb"));
            using var source = AccessDocument.Load(new MemoryStream(bytes));
            var blob = source.Forms["BoundForm2"].Streams.Single(s => s.Path.EndsWith("/Blob", StringComparison.Ordinal)).Payload.ToBytes();
            int start = FindUniquePayload(bytes, blob);
            // Substitute only the named label's kind and the form's DefaultView byte.
            // These synthetic records exercise identification, not control decoding.
            bytes[start + FindUniquePayload(blob, new byte[] { 100, 0, 53, 0, 0, 0, 159, 0 })] = (byte)kind;
            bytes[start + FindUniquePayload(blob, new byte[] { 48, 0, 0, 0, 147, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0 }) + 18] = 5;
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var assessment = document.AssessSave("copy.mdb", new AccessSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.Equal(AccessOperationStatus.Unsupported, assessment.Status);
            foreach (string name in new[] { feature, "split-form" }) {
                var finding = Assert.Single(assessment.Diagnostics, d => d.Code == "access.conversion.blocked." + name);
                Assert.Equal(document.Forms["BoundForm2"].Id.ToString(), finding.Location);
                Assert.Equal(OfficeConversionLossKind.Unassessed, finding.LossKind);
            }
            using var output = new MemoryStream();
            document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, AccessFormatProfile.Jet3, "loss", "loss")]
        [InlineData(AccessFileFormat.Mdb, AccessFormatProfile.Jet4, "loss", "loss")]
        [InlineData(AccessFileFormat.Accdb, AccessFormatProfile.Ace12, "loss", "blocked")]
        [InlineData(AccessFileFormat.Accdb, AccessFormatProfile.Ace16, "blocked", "blocked")]
        [InlineData(AccessFileFormat.Accdb, AccessFormatProfile.Ace17, "blocked", "blocked")]
        public void ApplicationConversionIdentifiesModernFeaturesByTargetAndOwner(AccessFileFormat format,
            AccessFormatProfile profile, string events, string designers) {
            using var document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            Assert.Equal(AccessFormatProfile.Ace14, document.Profile);
            document.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.Comment("Private validation text"));
            document.AssessSave().ThrowIfLoss();
            var options = new AccessSaveOptions { Format = format, Profile = profile, LossPolicy = OfficeLossPolicy.Report };
            var report = document.AssessSave(options);
            Assert.Equal(AccessOperationStatus.Unsupported, report.Status);
            Assert.True(report.HasLoss);
            Assert.Equal(profile, report.TargetProfile);
            void Finding(string code, Guid owner) {
                var finding = Assert.Single(report.Diagnostics, d => d.Code == "access.conversion." + code && d.Location == owner.ToString());
                Assert.Equal(OfficeConversionLossKind.Unassessed, finding.LossKind);
            }
            Finding(events + ".data-macro", document.Catalog["Contacts"].Id);
            Finding(designers + ".resources", document.Catalog["MSysResources"].Id);
            Finding(designers + ".embedded-macro", document.Forms["BoundForm1"].Id);
            Finding("blocked.form", document.Forms["BoundForm2"].Id);
            Finding("blocked.designer-theme", document.Reports["BoundReport"].Id);
            Assert.DoesNotContain(report.Diagnostics, d => d.Code == "access.conversion.blocked.designer-theme" && d.Location == document.Forms["BoundForm2"].Id.ToString());
            Finding("blocked.vba", document.Id);
            Assert.DoesNotContain(report.Diagnostics, d => d.Code.EndsWith(".embedded-macro", StringComparison.Ordinal) &&
                d.Location == document.Forms["BoundForm2"].Id.ToString());
            Assert.DoesNotContain(report.Diagnostics, d => d.Message.Contains("Private validation text"));
            using var output = new MemoryStream();
            output.WriteByte(42);
            var failure = Assert.Throws<AccessOperationNotSupportedException>(() => document.Save(output, options));
            Assert.Equal(report.Diagnostics.Select(d => d.Code), failure.Report.Diagnostics.Select(d => d.Code));
            Assert.Equal(new byte[] { 42 }, output.ToArray());
        }

        [Theory]
        [InlineData("Profiles/password-ace.accdb", "blocked.protection")]
        [InlineData("Readers/values-ace.accdb", "loss.complex.attachment")]
        [InlineData("Readers/values-ace.accdb", "loss.complex.multivalue")]
        public void ConversionCannotAcceptUnassessedNativeLoss(string file, string feature) {
            using var document = AccessDocument.Load(Fixture(file));
            var report = document.AssessSave("copy.mdb", new AccessSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.NotEqual(AccessOperationStatus.Supported, report.Status);
            Assert.Contains(report.Diagnostics, d => d.Code == "access.conversion." + feature &&
                d.LossKind == OfficeConversionLossKind.Unassessed && d.Location != null);
        }

        private static string Fixture(string name) => AccessTestFiles.Get(name);

        [Fact]
        public void DesktopParameterProjectionKeepsNativeQueryAndEvaluatesOnlySuppliedRows() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-jet4.mdb"));
            var query = source.Queries["ContactQuery"];
            var original = query.NativeRecords.Select(r => r.NativeBytes.ToBytes()).ToArray();
            source.Reports.Add("Listing", new AccessDesign("Example", 7200, 420).Bind(query)
                .TextBox("Person", source.Tables["Contacts"].Columns["DisplayName"], 0, 0, 3500, 360));
            using var stream = new MemoryStream();
            source.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var saved = copy.Queries["ContactQuery"];
            Assert.Equal(original, saved.NativeRecords.Select(r => r.NativeBytes.ToBytes()).ToArray());
            var plan = copy.Reports["Listing"].PrepareReport();
            Assert.True(plan.IsQuery);
            var rows = new[] { new AccessRowValues { ["DisplayName"] = "Supplied name" } };
            var detail = plan.Evaluate(rows, System.Globalization.CultureInfo.InvariantCulture, new DateTime(2026, 1, 1)).Single(s => s.Section == AccessSection.Detail);
            Assert.Equal("Supplied name", detail.Values["Person"]);
        }

        [Theory]
        [InlineData("jet4.mdb")]
        [InlineData("ace12.accdb")]
        public void DaoProjectionRequiresAnExactParameterPredicate(string file) {
            var bytes = File.ReadAllBytes(Fixture(file));
            using var source = AccessDocument.Load(new MemoryStream(bytes));
            new AccessDesign("Example").Bind(source.Queries["ContactsByGroup"]);
            var predicate = System.Text.Encoding.ASCII.GetBytes("GroupId = selectedGroup");
            int start = FindUniquePayload(bytes, predicate);
            bytes[start + Array.IndexOf(predicate, (byte)'=')] = (byte)'>';
            using var changed = AccessDocument.Load(new MemoryStream(bytes));
            var query = changed.Queries["ContactsByGroup"];
            Assert.Contains("GroupId > selectedGroup", query.Sql);
            Assert.Throws<NotSupportedException>(() => new AccessDesign("Example").Bind(query));
            Assert.Throws<NotSupportedException>(() => query.Rename("Lookup"));
            Assert.Throws<NotSupportedException>(() => query.Replace(AccessSelect.All(changed.Tables["Contacts"])));
            Assert.Throws<NotSupportedException>(() => changed.Queries.Remove("ContactsByGroup"));
            Assert.False(changed.IsModified);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void DeclaredVbaInventoryAndSourceAgreeWithAccessExports(string name) {
            using AccessDocument document = AccessDocument.Load(Fixture(name));
            Assert.Equal(AccessCatalogStatus.Decoded, document.VbaProject.CatalogStatus);
            AccessVbaModuleInfo module = Assert.Single(document.VbaProject.Modules);
            Assert.Equal("FixtureModule", module.Name); Assert.True(module.IsProcedural);
            Assert.True(module.SourceOffset > 0); Assert.Contains("VBA/VBAProject/VBA/", module.StoragePath);
            Assert.Equal("Attribute VB_Name = \"FixtureModule\"\r\n" + File.ReadAllText(Fixture(name + ".module.txt")).TrimEnd('\r','\n'), module.Source!.TrimEnd('\r','\n'));
            Assert.Contains(document.VbaProject.References, x => x.Name == "stdole");
            Assert.Contains(document.VbaProject.References, x => x.Name == "DAO");
            Assert.Contains(document.ApplicationStreams, x => x.Path.EndsWith("_VBA_PROJECT") && x.Payload.Length > 0);
            Assert.Contains(document.ApplicationStreams, x => x.Path == module.StoragePath);
            Assert.Equal(document.Catalog["FixtureForm"], document.Forms["FixtureForm"].CatalogEntry);
            Assert.Equal("Forms/0/", document.Forms["FixtureForm"].StoragePath);
            Assert.Single(document.Macros["FixtureMacro"].Definition!.Actions, AccessMacroAction.StopMacro);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        [InlineData("Designer/designer-ace12.accdb")]
        [InlineData("CodeBehind/code-behind-ace12.accdb")]
        public void MacroCreationTracksIdentityThroughRollbackAndSave(string file) {
            using var document = AccessDocument.Load(Fixture(file));
            string existing = document.Profile == AccessFormatProfile.Ace14 ? "StopHere" : "FixtureMacro";
            var original = document.Macros[existing];
            int macroCount = document.Macros.Count;
            Assert.True(document.Capabilities.Single(c => c.Operation == "application.macro.create").IsSupported);
            Assert.True(document.Capabilities.Single(c => c.Operation == "application.macro.edit").IsSupported);
            var count = document.Catalog.Count;
            Assert.Throws<ArgumentException>(() => document.Macros.Add("AutoExec", AccessMacroAction.Beep));
            Assert.Throws<ArgumentException>(() => document.Macros.Add(existing.ToLowerInvariant(), AccessMacroAction.StopMacro));
            AccessMacro discarded;
            using (document.BeginUpdate()) {
                discarded = document.Macros.Add("Review", AccessMacroAction.StopAllMacros);
                Assert.Same(discarded, document.Macros["Review"]);
                Assert.Contains(discarded.CatalogEntry, document.Catalog);
                discarded.Actions(AccessMacroAction.Beep);
            }
            Assert.Equal(count, document.Catalog.Count);
            Assert.Equal(macroCount, document.Macros.Count);
            Assert.Same(original, document.Macros[existing]);
            Assert.Throws<InvalidOperationException>(() => discarded.Actions(AccessMacroAction.StopMacro));
            var created = document.Macros.Add("Review", AccessMacroAction.StopAllMacros);
            document.Macros.Add("Another", AccessMacroAction.Beep);
            Assert.Same(created, document.Macros["Review"]);
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            Assert.Single(reopened.Macros["Review"].Definition!.Actions, AccessMacroAction.StopAllMacros);
            Assert.Single(reopened.Macros["Another"].Definition!.Actions, AccessMacroAction.Beep);
            Assert.Single(reopened.Macros[existing].Definition!.Actions, AccessMacroAction.StopMacro);
            Assert.Equal(macroCount + 2, reopened.Macros.Count);
            if (document.Profile == AccessFormatProfile.Ace14) {
                using var baseline = AccessDocument.Load(Fixture(file));
                var streams = reopened.ApplicationStreams.ToDictionary(s => s.Path);
                Assert.Equal(baseline.ApplicationStreams.Count + 2, streams.Count);
                foreach (var prior in baseline.ApplicationStreams) {
                    var bytes = streams[prior.Path].Payload.ToBytes();
                    if (prior.Path == "Scripts/\u0003DirData")
                        Assert.Equal(prior.Payload.ToBytes(), bytes.Take(prior.Payload.Length));
                    else Assert.Equal(prior.Payload.ToBytes(), bytes);
                }
                Assert.Equal(baseline.DataMacros.Select(m => m.Xml), reopened.DataMacros.Select(m => m.Xml));
                foreach (var prior in baseline.Macros) {
                    var saved = reopened.Macros[prior.Name];
                    Assert.Equal(prior.CatalogEntry.NativeId, saved.CatalogEntry.NativeId);
                    Assert.Equal(prior.StoragePath, saved.StoragePath);
                    Assert.Equal(prior.HasDefinition, saved.HasDefinition);
                }
                Assert.False(reopened.Capabilities.Single(c => c.Operation == "application.macro.remove").IsSupported);
            }
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void NavigationActionsPreserveOmittedOffsetsAndExplicitZero(string file) {
            using var document = AccessDocument.Load(Fixture(file));
            var macro = document.Macros["FixtureMacro"];
            Assert.Throws<ArgumentOutOfRangeException>(() => AccessMacroAction.GoToPage(0));
            Assert.Throws<ArgumentOutOfRangeException>(() => AccessMacroAction.GoToPage(1, Twips(-1)));
            Assert.Throws<ArgumentOutOfRangeException>(() => AccessMacroAction.GoToPage(1, Twips(0), Twips(32768)));
            Assert.Throws<ArgumentException>(() => AccessMacroAction.GoToPage(1, down: Twips(10)));
            macro.Actions(AccessMacroAction.Hourglass(true), AccessMacroAction.ShowAllRecords,
                AccessMacroAction.GoToPage(1), AccessMacroAction.GoToPage(2, Twips(0)),
                AccessMacroAction.GoToPage(3, Twips(120), Twips(240)), AccessMacroAction.FindNext, AccessMacroAction.Hourglass(false));
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var actions = reopened.Macros["FixtureMacro"].Definition!.Actions;
            Assert.Equal(7, actions.Count);
            Assert.True(Assert.IsType<AccessHourglassAction>(actions[0]).Enabled);
            Assert.Same(AccessMacroAction.ShowAllRecords, actions[1]);
            var first = Assert.IsType<AccessGoToPageAction>(actions[2]);
            Assert.Equal(1, first.PageNumber);
            Assert.Null(first.Right);
            Assert.Null(first.Down);
            var second = Assert.IsType<AccessGoToPageAction>(actions[3]);
            Assert.Equal(2, second.PageNumber);
            Assert.Equal(0, second.RightTwips);
            Assert.Null(second.Down);
            var third = Assert.IsType<AccessGoToPageAction>(actions[4]);
            Assert.Equal(3, third.PageNumber);
            Assert.Equal(120, third.RightTwips);
            Assert.Equal(240, third.DownTwips);
            Assert.Same(AccessMacroAction.FindNext, actions[5]);
            Assert.False(Assert.IsType<AccessHourglassAction>(actions[6]).Enabled);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void MessageActionsRetainUnicodeTitlesFlagsAndOrderAcrossLongRecords(string file) {
            using var document = AccessDocument.Load(Fixture(file));
            string message = new string((char)0x0141, 255);
            string title = new string('T', 255);
            var actions = Enumerable.Range(0, 32).Select(i =>
                AccessMacroAction.MessageBox(message, i == 0 ? null : title, (AccessMessageIcon)(16 * (i % 5)), beep: i % 2 == 0)).ToArray();
            var macro = document.Macros["FixtureMacro"];
            Assert.Throws<ArgumentException>(() => macro.Actions(actions.Concat(new[] { AccessMacroAction.Beep }).ToArray()));
            Assert.Throws<ArgumentException>(() => AccessMacroAction.MessageBox("  =HostFunction()"));
            Assert.Throws<ArgumentException>(() => AccessMacroAction.MessageBox("Plain", "=HostFunction()"));
            Assert.Throws<ArgumentException>(() => AccessMacroAction.MessageBox(message + "!"));
            Assert.Throws<ArgumentOutOfRangeException>(() => AccessMacroAction.MessageBox("Plain", icon: (AccessMessageIcon)13));
            Assert.False(document.IsModified);
            macro.Actions(actions);
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var restored = reopened.Macros["FixtureMacro"].Definition!.Actions;
            Assert.Equal(32, restored.Count);
            for (int i = 0; i < restored.Count; i++) {
                var notice = Assert.IsType<AccessMessageBoxAction>(restored[i]);
                Assert.Equal(message, notice.Message);
                Assert.Equal(i == 0 ? null : title, notice.Title);
                Assert.Equal(actions[i].Icon, notice.Icon);
                Assert.Equal(i % 2 == 0, notice.BeepEnabled);
            }
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb", "FixtureMacro")]
        [InlineData("Application/objects-ace12.accdb", "FixtureMacro")]
        [InlineData("CodeBehind/code-behind-ace12.accdb", "StopHere")]
        public void StandaloneActionsPreserveVbaAndRollBackInOrder(string file, string name) {
            using var document = AccessDocument.Load(Fixture(file));
            var macro = document.Macros[name];
            var source = document.VbaProject.Modules.Select(m => (m.Name, m.Source)).ToArray();
            if (document.Profile == AccessFormatProfile.Ace14) {
                Assert.True(document.Capabilities.Single(c => c.Operation == "application.macro.edit").IsSupported);
                Assert.False(document.Macros["~TMPCLPMacro"].HasDefinition);
                Assert.Throws<NotSupportedException>(() => document.Macros["AutoExec"].Actions(AccessMacroAction.Beep));
                Assert.Throws<NotSupportedException>(() => document.Macros["~TMPCLPMacro"].Actions(AccessMacroAction.Beep));
                Assert.Throws<NotSupportedException>(() => document.Macros.Remove("~TMPCLPMacro"));
            }
            Assert.Throws<ArgumentException>(() => macro.Actions(new AccessMacroAction[] { null! }));
            using (document.BeginUpdate()) {
                macro.Actions(AccessMacroAction.StopAllMacros);
                Assert.Single(macro.Definition!.Actions, AccessMacroAction.StopAllMacros);
            }
            Assert.Single(macro.Definition!.Actions, AccessMacroAction.StopMacro);
            macro.Actions(AccessMacroAction.Beep, AccessMacroAction.StopMacro);
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            Assert.Equal(new[] { AccessMacroAction.Beep, AccessMacroAction.StopMacro }, reopened.Macros[name].Definition!.Actions);
            Assert.Equal(source, reopened.VbaProject.Modules.Select(m => (m.Name, m.Source)));
            if (document.Profile == AccessFormatProfile.Ace14) {
                using var original = AccessDocument.Load(Fixture(file));
                var streams = reopened.ApplicationStreams.ToDictionary(s => s.Path);
                Assert.Equal(original.ApplicationStreams.Count, streams.Count);
                foreach (var streamInfo in original.ApplicationStreams.Where(s => s.Path != macro.StoragePath + "Blob"))
                    Assert.Equal(streamInfo.Payload.ToBytes(), streams[streamInfo.Path].Payload.ToBytes());
            }
        }

        [Theory]
        [InlineData("DesktopOracle/Batches.accdb")]
        [InlineData("DesktopOracle/Batches.mdb")]
        public void CreatedDesignersRetainBindingsAndDetachRolledBackControls(string file) {
            using var document = AccessDocument.Load(Fixture(file));
            var batches = document.Tables["Batches"];
            var item = batches.Columns["Item"];
            var design = new AccessDesign("Items", 7200, 1440)
                .Label("Title", "Item name", 100, 120, 1100, 360)
                .TextBox("ItemText", item, 1400, 120, 2800, 360)
                .Button("Done", "Finish", 4800, 120, 1400, 360);
            var prior = document.Dependencies;
            AccessDesigner discarded;
            using (document.BeginUpdate()) {
                discarded = document.Forms.Add("DirectoryForm", design);
                Assert.Contains(document.Dependencies, d => d.Kind == "control-source" && d.TargetObjectId == item.Id);
                Assert.Contains(discarded.CatalogEntry, document.Catalog);
            }
            Assert.Same(prior, document.Dependencies);
            Assert.DoesNotContain(discarded.CatalogEntry, document.Catalog);
            Assert.Throws<InvalidOperationException>(() => discarded.Caption = "Detached");
            var form = document.Forms.Add("DirectoryForm", design);
            form.Controls["Done"].Caption = "Complete";
            Assert.Throws<ArgumentOutOfRangeException>(() => form.Controls["ItemText"].Bounds = Bounds(1400, 1300, 2800, 360));
            Assert.Throws<ArgumentOutOfRangeException>(() => form.Controls["ItemText"].Bounds = Bounds(5000, 120, int.MaxValue, 360));
            var original = form.Definition;
            using (document.BeginUpdate()) {
                form.Controls["Done"].Bounds = Bounds(4800, 300, 1400, 360);
                Assert.Equal(300, form.Definition!.Children.Single().Children.Single(c => c.Name == "Done").TopTwips);
            }
            Assert.Same(original, form.Definition);
            form.Controls["ItemText"].Bounds = Bounds(1490, 210, 2300, 420);
            document.Reports.Add("DirectoryReport", design).Controls["ItemText"].Bind(batches.Columns["Units"]);
            Assert.Same(form, document.Forms["DirectoryForm"]);
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var root = reopened.Forms["DirectoryForm"].Definition!;
            Assert.Equal("Batches", root.RecordSource);
            var controls = Assert.Single(root.Children).Children;
            Assert.Equal("Complete", controls.Single(c => c.Name == "Done").Caption);
            var text = controls.Single(c => c.Name == "ItemText");
            Assert.Equal("Item", text.ControlSource);
            Assert.Equal(1490, text.LeftTwips);
            Assert.Equal(210, text.TopTwips);
            Assert.Equal(2300, text.WidthTwips);
            Assert.Equal(420, text.HeightTwips);
            Assert.Equal("Units", reopened.Reports["DirectoryReport"].Definition!.Children.Single().Children.Single(c => c.Name == "ItemText").ControlSource);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void EventBindingsStayWithTheirOwnersDuringLayoutEdits(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Batches").Columns.Add("Item", AccessDataType.ShortText);
            var field = schema.Tables["Batches"].Columns["Item"];
            var form = schema.Forms.Add("Inventory", new AccessDesign("Items")
                .TextBox("Product", field, 100, 100, 2400, 360)
                .Button("Done", "Close", 2800, 100, 1200, 360));
            schema.Macros.Add("Halt", AccessMacroAction.StopMacro);
            schema.Macros.Add("Quiet", AccessMacroAction.StopAllMacros);
            form.SetEventBinding(AccessEventKind.Load, "Halt");
            form.SetEventBinding(AccessEventKind.BeforeUpdate, "Quiet");
            form.SetEventBinding(AccessEventKind.BeforeUpdate, "Halt", "Product");
            form.SetEventBinding(AccessEventKind.Change, "Quiet", "Product");
            form.SetEventBinding(AccessEventKind.Enter, "Halt", "Product");
            form.SetEventBinding(AccessEventKind.DoubleClick, "Quiet", "Done");
            form.SetEventBinding(AccessEventKind.KeyDown, "Quiet", "Product");
            form.SetEventBinding(AccessEventKind.MouseUp, "Halt", "Product");
            form.SetEventBinding(AccessEventKind.BeforeInsert, "Halt");
            form.SetEventBinding(AccessEventKind.Error, "Quiet");
            if (format == AccessFileFormat.Mdb) {
                Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Unload, "Halt"));
                Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Undo, "Halt", "Product"));
            } else {
                form.SetEventBinding(AccessEventKind.Unload, "Halt");
                form.SetEventBinding(AccessEventKind.Undo, "Quiet", "Product");
            }
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.NoData, "Quiet"));
            Assert.Throws<NotSupportedException>(() => form.EditLayout(d => d.RemoveControl("Done")));
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Change, "Quiet", "Done"));
            Assert.Throws<ArgumentException>(() => form.SetEventBinding(AccessEventKind.Current, "Halt", "Product"));
            Assert.Throws<ArgumentException>(() => form.SetEventBinding(AccessEventKind.Exit, "Halt"));
            Assert.Throws<NotSupportedException>(() => form.CreateFormPreview(new AccessRowValues { ["Item"] = "Example" }, System.Globalization.CultureInfo.InvariantCulture, new DateTime(2025, 1, 23)));
            using (schema.BeginUpdate()) {
                form.SetEventBinding(AccessEventKind.Change, null, "Product");
                form.SetEventBinding(AccessEventKind.Load, "Quiet");
            }
            form.SetEventBinding(AccessEventKind.Enter, null, "Product");
            form.EditLayout(d => d.Label("Title", "Products", 100, 600, 2400, 360));
            using var buffer = new MemoryStream();
            schema.Save(buffer);
            buffer.Position = 0;
            using var reopened = AccessDocument.Load(buffer);
            var root = reopened.Forms["Inventory"].Definition!;
            var events = root.EventBindings.ToDictionary(e => e.Kind, e => e.Expression);
            Assert.Equal("Quiet", events[AccessEventKind.BeforeUpdate]);
            Assert.Equal("Halt", events[AccessEventKind.Load]);
            var controls = Assert.Single(root.Children).Children;
            var product = controls.Single(c => c.Name == "Product").EventBindings.ToDictionary(e => e.Kind, e => e.Expression);
            Assert.Equal("Quiet", product[AccessEventKind.Change]);
            Assert.Equal("Quiet", product[AccessEventKind.KeyDown]);
            Assert.Equal("Halt", product[AccessEventKind.MouseUp]);
            Assert.Equal("Halt", events[AccessEventKind.BeforeInsert]);
            Assert.Equal("Quiet", events[AccessEventKind.Error]);
            if (format == AccessFileFormat.Accdb) {
                Assert.Equal("Halt", events[AccessEventKind.Unload]);
                Assert.Equal("Quiet", product[AccessEventKind.Undo]);
            } else {
                Assert.False(events.ContainsKey(AccessEventKind.Unload));
                Assert.False(product.ContainsKey(AccessEventKind.Undo));
            }
            Assert.Equal("Halt", product[AccessEventKind.BeforeUpdate]);
            Assert.False(product.ContainsKey(AccessEventKind.Enter));
            var button = Assert.Single(controls.Single(c => c.Name == "Done").EventBindings);
            Assert.Equal(AccessEventKind.DoubleClick, button.Kind);
            Assert.Equal("Quiet", button.Expression);
        }

        [Theory]
        [InlineData("DesktopOracle/Batches.mdb")]
        [InlineData("DesktopOracle/Batches.accdb")]
        public void DesignerEventEditsPreserveLongCaptionsVbaAndSiblingMacros(string file) {
            using var document = AccessDocument.Load(Fixture(file));
            var field = document.Tables["Batches"].Columns["Item"];
            var caption = new string('Ł', 130);
            var form = document.Forms.Add("Inventory", new AccessDesign(caption)
                .Label("Title", "Title", 0, 0, 1200, 400)
                .TextBox("ItemText", field, 1500, 0, 2800, 400)
                .Button("Done", "Finish", 4800, 120, 1400, 360));
            Assert.True(document.Capabilities.Single(x => x.Operation == "application.events.write").IsSupported);
            document.Macros.Add("StopReview", AccessMacroAction.StopMacro);
            form.CodeBehind("Private Sub Title_Click()\r\n    ' Inert fixture\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Title");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "StopReview", "ItemText");
            form.SetEventBinding(AccessEventKind.Open, "StopReview");
            form.SetEventBinding(AccessEventKind.Click, "StopReview", "Done");
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.AfterUpdate, "StopReview", "Done"));
            using (document.BeginUpdate()) {
                form.SetEventBinding(AccessEventKind.Click, null, "Title");
                form.SetEventBinding(AccessEventKind.Click, null, "Done");
                Assert.Empty(form.Definition!.Children.Single().Children.Single(c => c.Name == "Done").EventBindings);
                form.Caption = "Changed";
            }
            form.SetEventBinding(AccessEventKind.Open, null);
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var root = reopened.Forms["Inventory"].Definition!;
            Assert.Equal(caption, root.Caption);
            Assert.Empty(root.EventBindings);
            var controls = Assert.Single(root.Children).Children;
            Assert.Equal("[Event Procedure]", Assert.Single(controls.Single(c => c.Name == "Title").EventBindings).Expression);
            Assert.Equal("StopReview", Assert.Single(controls.Single(c => c.Name == "ItemText").EventBindings).Expression);
            var button = controls.Single(c => c.Name == "Done");
            Assert.Equal("Finish", button.Caption);
            Assert.Equal("StopReview", Assert.Single(button.EventBindings).Expression);
            Assert.Contains("Title_Click", reopened.GetVbaProject().GetModule("Form_Inventory").Source);
            Assert.Single(reopened.Macros["StopReview"].Definition!.Actions, AccessMacroAction.StopMacro);
        }

        [Fact]
        public void DesignRejectsForeignFieldsAndInvalidGeometryBeforeChangingCatalog() {
            using var document = AccessDocument.Load(Fixture("DesktopOracle/Batches.accdb"));
            using var other = AccessDocument.Load(Fixture("DesktopOracle/Batches.accdb"));
            var design = new AccessDesign("Items", 7200, 1440);
            Assert.Throws<ArgumentOutOfRangeException>(() => design.Label("Title", "Title", 1, 0, int.MaxValue, 360));
            design.TextBox("ValueBox", other.Tables["Batches"].Columns["Item"], 0, 0, 1200, 360);
            Assert.Throws<ArgumentException>(() => design.Button("valuebox", "View", 1300, 0, 1200, 360));
            Assert.Throws<ArgumentException>(() => document.Reports.Add("Foreign", design));
            Assert.Empty(document.Reports);
            Assert.False(document.IsModified);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void CheckedSaveRequiresTheCurrentMacroTargetAndCompleteCatalog(AccessFileFormat format) {
            var strict = new AccessSaveOptions { RequireResolvedDesignerEvents = true, LossPolicy = OfficeLossPolicy.Report };
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var review = model.Macros.Add("Review", AccessMacroAction.StopMacro);
            var form = model.Forms.Add("Editor", new AccessDesign("Items").Label("Title", "Items", 0, 0, 1200, 360));
            form.SetEventBinding(AccessEventKind.Click, "Missing", "Title");
            var issue = Assert.Single(model.AssessSave(strict).Diagnostics);
            Assert.Equal("access.events.unresolved", issue.Code);
            Assert.Equal(form.Id.ToString(), issue.Location);
            using (model.BeginUpdate()) form.BindMacro(AccessEventKind.Click, review, "Title");
            Assert.Equal(AccessOperationStatus.Unsupported, model.AssessSave(strict).Status);
            form.BindMacro(AccessEventKind.Click, review, "Title");
            using var stream = new MemoryStream();
            model.Save(stream, strict);
            stream.Position = 0;
            using var partial = AccessDocument.Load(stream, new AccessLoadOptions { DecodeApplicationObjects = false });
            Assert.Equal("access.events.incomplete-catalog", Assert.Single(partial.AssessSave(strict).Diagnostics).Code);
            Assert.Equal(AccessOperationStatus.Supported, partial.AssessSave().Status);
            stream.Position = 0;
            using var complete = AccessDocument.Load(stream);
            Assert.Equal(AccessOperationStatus.Supported, complete.AssessSave(strict).Status);
        }

        [Fact]
        public void ClickMacroCanBeClearedRecreatedAndRolledBackWithoutChangingOtherControls() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var form = document.Forms["BoundForm1"];
            AccessDesignerNode Title(AccessDesigner host) =>
                host.Definition!.Children.Single(n => n.Name == "Detail").Children.Single(n => n.Name == "Title1");
            Assert.Throws<NotSupportedException>(() => form.SetClickMacro("DisplayName1", AccessMacroAction.Beep));
            Assert.Throws<ArgumentException>(() => form.SetClickMacro("Title1"));
            using (document.BeginUpdate()) {
                form.SetClickMacro("Title1", AccessMacroAction.Beep);
                Assert.Single(Title(form).EventBindings.Single().EmbeddedMacro!.Actions, AccessMacroAction.Beep);
            }
            Assert.Single(Title(form).EventBindings.Single().EmbeddedMacro!.Actions, AccessMacroAction.StopMacro);
            form.SetEventBinding(AccessEventKind.Click, null, "Title1");
            Assert.Empty(Title(form).EventBindings);
            form.SetClickMacro("Title1", AccessMacroAction.Beep, AccessMacroAction.MessageBox("Hello"),
                AccessMacroAction.GoToPage(2, 120, 240), AccessMacroAction.StopMacro);
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var click = Assert.Single(Title(reopened.Forms["BoundForm1"]).EventBindings);
            Assert.Equal("[Embedded Macro]", click.Expression);
            Assert.Collection(click.EmbeddedMacro!.Actions,
                action => Assert.Same(AccessMacroAction.Beep, action),
                action => {
                    var notice = Assert.IsType<AccessMessageBoxAction>(action);
                    Assert.Equal("Hello", notice.Message);
                    Assert.Null(notice.Title);
                    Assert.True(notice.BeepEnabled);
                },
                action => {
                    var page = Assert.IsType<AccessGoToPageAction>(action);
                    Assert.Equal(2, page.PageNumber);
                    Assert.Equal(120, page.RightTwips);
                    Assert.Equal(240, page.DownTwips);
                },
                action => Assert.Same(AccessMacroAction.StopMacro, action));
        }

        [Theory]
        [InlineData("orphan")]
        [InlineData("duplicate-payload")]
        [InlineData("duplicate-marker")]
        [InlineData("named")]
        [InlineData("wrong-width")]
        public void InconsistentClickRecordsRemainUnresolvedAndSurviveOtherEdits(string variant) {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            AccessDesignerNode Title(AccessDesigner host) => host.Definition!.Children.Single(n => n.Name == "Detail")
                .Children.Single(c => c.Name == "Title1");
            var original = source.Forms["BoundForm1"];
            var blob = original.Streams.Single(s => s.Path.EndsWith("/Blob", StringComparison.Ordinal));
            var bytes = blob.Payload.ToBytes();
            var marker = Title(original).Properties.Single(p => p.NativeCode == 126);
            var payload = Title(original).Properties.Single(p => p.NativeCode == 491);
            var record = variant == "duplicate-payload" ? payload : marker;
            int start = record.PayloadOffset - 18;
            int end = record.PayloadOffset + record.Payload.Length;
            if (variant == "orphan")
                bytes = bytes.Take(start).Concat(bytes.Skip(end)).ToArray();
            else if (variant == "named")
                bytes[marker.PayloadOffset] = (byte)'X';
            else if (variant == "wrong-width")
                bytes[payload.PayloadOffset - 8] = 8;
            else
                bytes = bytes.Take(end).Concat(bytes.Skip(start)).ToArray();
            using var input = new MemoryStream();
            source.NativeDatabase!.BuildApplicationStreamReplacement(new Dictionary<string, byte[]> { [blob.Path] = bytes },
                16 * 1024 * 1024, default).Write(input, default);
            input.Position = 0;
            using var document = AccessDocument.Load(input);
            var form = document.Forms["BoundForm1"];
            var title = Title(form);
            if (variant == "orphan") Assert.Empty(title.EventBindings);
            else Assert.Null(Assert.Single(title.EventBindings).EmbeddedMacro);
            var strict = new AccessSaveOptions { RequireResolvedDesignerEvents = true };
            Assert.Contains(document.AssessSave(strict).Diagnostics, d => d.Code == "access.events.unresolved" && d.Location == form.Id.ToString());
            var audit = document.Audit();
            var reference = Assert.Single(audit.References, r => r.SourceName == form.Name && r.TargetKind == "embedded-macro");
            Assert.Equal("unresolved", reference.Status);
            var properties = audit.Objects.Single(o => o.Kind == "form" && o.Name == form.Name).Properties;
            int copies = variant == "duplicate-payload" ? 2 : 1;
            Assert.Equal(copies, properties.Count(p => p.Name.StartsWith(reference.SourceMember + ".embeddedMacro.payloads[", StringComparison.Ordinal)));
            Assert.Contains(document.AssessSave("copy.mdb").Diagnostics, d =>
                d.Code == "access.conversion.loss.embedded-macro" && d.Location == form.Id.ToString());
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Click, null, "Title1"));
            Assert.Throws<NotSupportedException>(() => form.SetClickMacro("Title1", AccessMacroAction.Beep));
            Assert.False(document.IsModified);
            form.Caption = "New caption";
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var reopened = AccessDocument.Load(output);
            var retained = Title(reopened.Forms["BoundForm1"]).Properties.Where(p => p.NativeCode == 491).ToArray();
            Assert.Equal(copies, retained.Length);
            Assert.All(retained, p => Assert.Equal(payload.Payload.ToBytes(), p.Payload.ToBytes()));
        }

        [Fact]
        public void UnknownEmbeddedActionCannotBeDiscardedThroughClickRebinding() {
            string path = Fixture("Designer/designer-ace12.accdb");
            using var original = AccessDocument.Load(path);
            AccessDesignerEvent Click(AccessDesigner host) => host.Definition!.Children.Single(n => n.Name == "Detail")
                .Children.Single(c => c.Name == "Title1").EventBindings.Single();
            byte[] action = Click(original.Forms["BoundForm1"]).NativeEmbeddedMacro!.ToBytes();
            byte[] bytes = File.ReadAllBytes(path);
            // The standalone AutoExec macro has the same action bytes. Select the embedded property record.
            var property = new byte[] { 19, 1, 0, 0, 235, 1, 17, 0, 0, 0, 4, 0, 0, 0, 76, 0, 0, 0 };
            int offset = bytes.AsSpan().IndexOf(property.Concat(action).ToArray());
            Assert.True(offset >= 0);
            bytes[offset + property.Length + 40] = 255; // Unknown action in the version 33 record.
            using var input = new MemoryStream(bytes);
            using var document = AccessDocument.Load(input);
            var form = document.Forms["BoundForm1"];
            Assert.Null(Click(form).EmbeddedMacro);
            var audit = document.Audit();
            var binding = Assert.Single(audit.References, r => r.SourceName == form.Name && r.Kind == "event-binding");
            Assert.Equal("unresolved", binding.Status);
            Assert.Equal("embedded-macro", binding.TargetKind);
            Assert.Null(binding.TargetName);
            Assert.Contains(audit.Objects.Single(o => o.Kind == "form" && o.Name == form.Name).Properties,
                p => p.Name == binding.SourceMember + ".embeddedMacro.status" && p.Value == "opaque");
            Assert.Contains(document.AssessSave("copy.mdb").Diagnostics, d =>
                d.Code == "access.conversion.loss.embedded-macro" && d.Location == form.Id.ToString());
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Click, null, "Title1"));
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Click, "Halt", "Title1"));
            Assert.Throws<NotSupportedException>(() => form.SetClickMacro("Title1", AccessMacroAction.Beep));
            Assert.False(document.IsModified);
            form.Caption = "New caption";
            Assert.Equal(255, Click(form).NativeEmbeddedMacro!.ToBytes()[40]);
        }

        [Fact]
        public void DesignerEditsKeepEmbeddedEventsAndRefreshBindingsOnRollbackAndReopen() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var form = document.Forms["BoundForm1"];
            var id = document.Tables["Contacts"].Columns["Id"];
            AccessDesignerNode Control(string name) =>
                form.Definition!.Children.Single(n => n.Name == "Detail").Children.Single(n => n.Name == name);
            var click = Assert.Single(Control("Title1").EventBindings).NativeEmbeddedMacro!.ToBytes();
            var dependencies = document.Dependencies;
            using (document.BeginUpdate()) {
                form.Caption = "Customer directory";
                form.Controls["DisplayName1"].Bind(id);
                Assert.Equal("Id", Control("DisplayName1").ControlSource);
                Assert.Contains(document.Dependencies, d => d.Kind == "control-source" && d.TargetObjectId == id.Id);
            }
            Assert.Equal("Synthetic form 1", form.Definition!.Caption);
            Assert.Equal("DisplayName", Control("DisplayName1").ControlSource);
            Assert.Equal(dependencies, document.Dependencies);
            Assert.Throws<ArgumentException>(() => form.Controls["DisplayName1"].Bind(document.Tables["Groups"].Columns["Id"]));
            Assert.Throws<NotSupportedException>(() => form.Controls["DisplayName1"].Caption = "Wrong property");
            form.Controls["Title1"].Caption = "Customer identifier";
            form.Controls["DisplayName1"].Bind(id);
            document.Reports["BoundReport"].Caption = "Customer summary";
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var detail = reopened.Forms["BoundForm1"].Definition!.Children.Single(n => n.Name == "Detail");
            var label = detail.Children.Single(n => n.Name == "Title1");
            Assert.Equal("Customer identifier", label.Caption);
            Assert.Equal(click, Assert.Single(label.EventBindings).NativeEmbeddedMacro!.ToBytes());
            Assert.Equal("Id", detail.Children.Single(n => n.Name == "DisplayName1").ControlSource);
            Assert.Equal("Customer summary", reopened.Reports["BoundReport"].Definition!.Caption);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        public void CompactJetFormsExposeBoundControlsAndProtectComboSourcesAndNameMaps(int number) {
            var path = Fixture("Designer/designer-jet4.mdb");
            using var document = AccessDocument.Load(path);
            var form = document.Forms["BoundForm" + number];
            var root = Assert.IsType<AccessDesignerNode>(form.Definition);
            Assert.Equal(AccessFormView.Single, form.DefaultView);
            Assert.Equal("Synthetic form " + number, root.Caption);
            Assert.Equal("Contacts", root.RecordSource);
            Assert.Equal(4800, root.WidthTwips);
            var detail = Assert.Single(root.Children, n => n.Name == "Detail");
            Assert.Equal(3600, detail.HeightTwips);
            Assert.Collection(detail.Children,
                label => Assert.Equal("Caption 1", label.Caption),
                text => Assert.Equal("DisplayName", text.ControlSource),
                combo => {
                    Assert.Equal("GroupChoice" + number, combo.Name);
                    Assert.Equal((ushort)111, combo.NativeKind);
                    Assert.Equal("GroupId", combo.ControlSource);
                    Assert.Equal("Table/Query", combo.RowSourceType);
                    Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
                    Assert.Empty(combo.EventBindings);
                    Assert.Equal(120, combo.LeftTwips);
                    Assert.Equal(1320, combo.TopTwips);
                    Assert.Equal(3000, combo.WidthTwips);
                    Assert.Equal(360, combo.HeightTwips);
                });
            Assert.Contains(document.Dependencies, d => d.SourceObjectId == form.Id &&
                d.Kind == "control-source" && d.TargetObjectId == document.Tables["Contacts"].Columns["GroupId"].Id);
            Assert.Contains(document.Dependencies, d => d.SourceObjectId == form.Id && d.Kind == "row-source" && d.TargetObjectId == null);
            Assert.Throws<NotSupportedException>(() => form.Controls["GroupChoice" + number].Caption = "Changed");
            var id = document.Tables["Contacts"].Columns["Id"];
            Assert.Throws<NotSupportedException>(() => form.Controls["GroupChoice" + number].Bind(id));
            if (number == 1) {
                Assert.Throws<NotSupportedException>(() => form.Controls["DisplayName1"].Bind(id));
                Assert.Throws<NotSupportedException>(() => form.Controls["DisplayName1"].Expression = AccessExpression.Parse("=[Id]+1"));
            }
            Assert.Throws<NotSupportedException>(() => form.Controls["GroupChoice" + number].Bounds = Bounds(120, 720, 100, 100));
            Assert.False(document.IsModified);
            using var output = new MemoryStream();
            document.Save(output);
            Assert.Equal(File.ReadAllBytes(path), output.ToArray());
        }

        [Fact]
        public void CompactControlBoundsHonorTemplatesAndPreserveBindingsAcrossResizes() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-jet4.mdb"));
            var form = document.Forms["BoundForm1"];
            var report = document.Reports["BoundReport"];
            using (document.BeginUpdate()) {
                form.Controls["GroupChoice1"].Bounds = Bounds(160, 1350, 3080, 410);
                Assert.Throws<ArgumentOutOfRangeException>(() => form.Width = Twips(3239));
                Assert.Throws<ArgumentOutOfRangeException>(() => form.Sections[AccessSection.Detail].Height = Twips(1759));
            }
            Assert.False(document.IsModified);
            Assert.Throws<ArgumentOutOfRangeException>(() => form.Controls["Title1"].Bounds = Bounds(4799, 0, 2, 100));
            Assert.Throws<NotSupportedException>(() => form.Controls["DisplayName1"].Bounds = Bounds(120, 1320, 3000, 360));
            Assert.Throws<KeyNotFoundException>(() => form.Sections[AccessSection.PageHeader].Height = Twips(500));
            Assert.False(document.IsModified);

            form.Controls["Title1"].Bounds = Bounds(150, 140, 3100, 380);
            form.Controls["DisplayName1"].Bounds = Bounds(155, 750, 3090, 400);
            form.Controls["GroupChoice1"].Bounds = Bounds(160, 1350, 3080, 410);
            form.Width = Twips(3250);
            form.Sections[AccessSection.Detail].Height = Twips(1760);
            report.Controls["Label0"].Bounds = Bounds(110, 150, 3910, 410);
            report.Width = Twips(4020);
            report.Sections[AccessSection.Detail].Height = Twips(560);
            report.Sections[AccessSection.PageHeader].Height = Twips(800);
            report.Sections[AccessSection.PageFooter].Height = Twips(900);

            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var layout = copy.Forms["BoundForm1"].Definition!;
            Assert.Equal(3250, layout.WidthTwips);
            var detail = layout.Children.Single(c => c.Name == "Detail");
            Assert.Equal(1760, detail.HeightTwips);
            var title = detail.Children.Single(c => c.Name == "Title1");
            Assert.Equal(150, title.LeftTwips);
            Assert.Equal(3100, title.WidthTwips);
            var text = detail.Children.Single(c => c.Name == "DisplayName1");
            Assert.Equal("DisplayName", text.ControlSource);
            Assert.Equal(750, text.TopTwips);
            Assert.Equal(400, text.HeightTwips);
            var combo = detail.Children.Single(c => c.Name == "GroupChoice1");
            Assert.Equal("GroupId", combo.ControlSource);
            Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
            Assert.Equal(160, combo.LeftTwips);
            Assert.Equal(1350, combo.TopTwips);
            Assert.Equal(3080, combo.WidthTwips);
            Assert.Equal(410, combo.HeightTwips);
            var printed = copy.Reports["BoundReport"].Definition!;
            Assert.Equal(4020, printed.WidthTwips);
            Assert.Equal(800, printed.Children.Single(c => c.Name == "PageHeaderSection").HeightTwips);
            Assert.Equal(900, printed.Children.Single(c => c.Name == "PageFooterSection").HeightTwips);
            var body = printed.Children.Single(c => c.Name == "Detail");
            Assert.Equal(560, body.HeightTwips);
            Assert.Equal(3910, Assert.Single(body.Children).WidthTwips);
        }

        [Fact]
        public void CompactDesktopCaptionsRoundTripWithoutChangingBindingsOrSiblingStreams() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-jet4.mdb"));
            Assert.True(document.Capabilities.Single(c => c.Operation == "application.designer.edit").IsSupported);
            Assert.True(document.Capabilities.Single(c => c.Operation == "application.events.write").IsSupported);
            var original = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.ToBytes());
            var form = document.Forms["BoundForm2"];
            var report = document.Reports["BoundReport"];
            using (document.BeginUpdate()) {
                form.Caption = "Temporary";
                report.Controls["Label0"].Caption = "In progress";
                Assert.Equal("Temporary", form.Definition!.Caption);
            }
            Assert.Equal("Synthetic form 2", form.Definition!.Caption);
            Assert.False(document.IsModified);

            string longCaption = new string('Q', 128);
            form.Controls["Title2"].Caption = "Zażółć";
            form.Caption = "Contacts";
            report.Caption = "Customer summary";
            report.Controls["Label0"].Caption = longCaption;
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var savedForm = copy.Forms["BoundForm2"];
            var savedReport = copy.Reports["BoundReport"];
            var detail = savedForm.Definition!.Children.Single(n => n.Name == "Detail");
            Assert.Equal("Contacts", savedForm.Definition.Caption);
            Assert.Equal("Zażółć", detail.Children.Single(n => n.Name == "Title2").Caption);
            Assert.Equal("SELECT Id, Label FROM Groups; ", detail.Children.Single(n => n.Name == "GroupChoice2").RowSource);
            Assert.Equal("Customer summary", savedReport.Definition!.Caption);
            Assert.Equal(longCaption, savedReport.Definition.Children.Single(n => n.Name == "Detail").Children.Single().Caption);
            Assert.Equal(360, savedReport.ReadPageSettings(11908, 16840).LeftMarginTwips);
            Assert.Equal(original.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                if (stream.Path != savedForm.StoragePath + "Blob" && stream.Path != savedReport.StoragePath + "Blob")
                    Assert.Equal(original[stream.Path], stream.Payload.ToBytes());

            savedForm.Caption = "Synthetic form 2";
            savedForm.Controls["Title2"].Caption = "Caption 1";
            savedReport.Caption = "Bound report";
            savedReport.Controls["Label0"].Caption = "Synthetic report output";
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.ToBytes());
        }

        [Fact]
        public void ExpandedAceDesignerTreeAgreesWithIndependentNamedControlsAndSections() {
            using AccessDocument document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            AccessDesigner form = document.Forms["BoundForm1"]; AccessDesignerNode definition = Assert.IsType<AccessDesignerNode>(form.Definition);
            Assert.Equal("Synthetic form 1", definition.Caption); Assert.Equal("Contacts", definition.RecordSource); Assert.Equal(4800, definition.WidthTwips);
            AccessDesignerNode section = Assert.Single(definition.Children, x => x.NativeKind == 152);
            Assert.Equal("Detail", section.Name); Assert.Equal(3600, section.HeightTwips); Assert.Equal(3, section.Children.Count);
            Assert.Equal("Caption 1", section.Children.Single(x => x.Name == "Title1").Caption);
            AccessDesignerEvent click = Assert.Single(section.Children.Single(x => x.Name == "Title1").EventBindings);
            Assert.Equal(AccessEventKind.Click, click.Kind); Assert.Equal("[Embedded Macro]", click.Expression);
            Assert.Single(click.EmbeddedMacro!.Actions, AccessMacroAction.StopMacro); Assert.Equal(76, click.NativeEmbeddedMacro!.Length);
            Assert.Equal("DisplayName", section.Children.Single(x => x.Name == "DisplayName1").ControlSource);
            AccessDesignerNode combo = section.Children.Single(x => x.Name == "GroupChoice1"); Assert.Equal((ushort)111, combo.NativeKind);
            Assert.Equal("GroupId", combo.ControlSource); Assert.Equal("SELECT Id, Label FROM Groups; ", combo.RowSource);
            Assert.Equal("Forms/1/", document.Forms["BoundForm2"].StoragePath);
            Assert.Equal("Synthetic form 2", document.Forms["BoundForm2"].Definition!.Caption);
            Assert.Equal("Contacts", document.Reports["BoundReport"].Definition!.RecordSource);
            Assert.Contains(document.Dependencies, x => x.SourceObjectId == form.Id && x.Kind == "record-source" && x.TargetObjectId == document.Tables["Contacts"].Id);
            Assert.Contains(document.Dependencies, x => x.SourceObjectId == form.Id && x.Kind == "control-source" && x.TargetObjectId == document.Tables["Contacts"].Columns["DisplayName"].Id);
            Assert.Contains(document.Dependencies, x => x.Kind == "row-source" && x.TargetObjectId == null);
            Assert.Equal("Synthetic OfficeIMO application", document.Properties["AppTitle"]);
            Assert.Contains("Zażółć gęślą jaźń", document.VbaProject.Modules.Single().Source);
            Assert.Single(document.Macros["AutoExec"].Definition!.Actions, AccessMacroAction.StopMacro);
            AccessDataMacroInfo dataMacro = Assert.Single(document.DataMacros);
            Assert.Equal(document.Catalog["Contacts"], dataMacro.CatalogEntry); Assert.Equal("AfterInsert", dataMacro.Event.ToString());
            Assert.Contains("Inert synthetic data macro", dataMacro.Xml); Assert.IsType<AccessDataMacroComment>(Assert.Single(dataMacro.Statements!));
            AccessResourceInfo resource = Assert.Single(document.Resources); Assert.Equal("Office Theme", resource.Name); Assert.Equal("thmx", resource.Type);
            Assert.NotNull(resource.Data); Assert.Single(resource.Data!.EnumerateAttachments());
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb", true)]
        [InlineData("Application/objects-ace12.accdb", true)]
        [InlineData("Designer/designer-jet4.mdb", true)]
        [InlineData("Designer/designer-ace12.accdb", true)]
        [InlineData("Profiles/password-jet4.mdb", true)]
        [InlineData("Profiles/password-ace.accdb", true)]
        [InlineData("Application/objects-ace12.accdb", false)]
        public void NoOpSavePreservesWholeFileAndEveryApplicationPayload(string name, bool decode) {
            byte[] original = File.ReadAllBytes(Fixture(name)); using MemoryStream input = new MemoryStream(original);
            using AccessDocument document = AccessDocument.Load(input, new AccessLoadOptions { DecodeCatalog = decode });
            Assert.Equal(AccessOperationStatus.Supported, document.AssessSave().Status);
            using MemoryStream output = new MemoryStream(); output.WriteByte(42); document.Save(output);
            Assert.Equal(original, output.ToArray()); Assert.Equal(0, output.Position); Assert.True(output.CanWrite);
            using AccessDocument reloaded = AccessDocument.Load(output, new AccessLoadOptions { DecodeCatalog = decode });
            Assert.Equal(document.Inspection!.Sha256, reloaded.Inspection!.Sha256);
            Assert.Equal(document.ApplicationStreams.Select(x => x.Path), reloaded.ApplicationStreams.Select(x => x.Path));
            foreach (AccessStorageStream stream in document.ApplicationStreams) Assert.Equal(stream.Payload.ToBytes(), reloaded.ApplicationStreams.Single(x => x.Path == stream.Path).Payload.ToBytes());
        }

        [Fact]
        public void NoOpPathSaveHonorsConflictsAndChangedSourceWithoutReplacingOutput() {
            string root = Path.Combine(Path.GetTempPath(), "OfficeIMO-Access-Preserve-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(root);
            try {
                string source = Path.Combine(root, "source.accdb"), target = Path.Combine(root, "target.accdb");
                byte[] original = File.ReadAllBytes(Fixture("Application/objects-ace12.accdb")); File.WriteAllBytes(source, original);
                using AccessDocument document = AccessDocument.Load(source); document.Save(target);
                Assert.Equal(original, File.ReadAllBytes(target));
                Assert.Throws<IOException>(() => document.Save(target, new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail })); Assert.Equal(original, File.ReadAllBytes(target));
                AccessSaveOptions options = new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Replace };
                document.Save(source, options); Assert.Equal(original, File.ReadAllBytes(source));
                File.WriteAllBytes(source, File.ReadAllBytes(Fixture("ace12.accdb")));
                Assert.Throws<IOException>(() => document.Save(target, options)); Assert.Equal(original, File.ReadAllBytes(target));
                using CancellationTokenSource canceled = new CancellationTokenSource(); canceled.Cancel();
                Assert.Throws<OperationCanceledException>(() => document.Save(Path.Combine(root,"canceled.accdb"), cancellationToken:canceled.Token));
                Assert.False(File.Exists(Path.Combine(root,"canceled.accdb")));
            } finally { Directory.Delete(root, true); }
        }

        [Fact]
        public void NativeApplicationMetadataHonorsLimitsAndImplicitDefaultsStayOpaque() {
            Assert.Equal("MaxMetadataBytes", Assert.Throws<OfficeLimitExceededException>(() => AccessDocument.Load(Fixture("Application/objects-ace12.accdb"), new AccessLoadOptions { MaxMetadataBytes = 20_000 })).LimitName);
            using AccessDocument document = AccessDocument.Load(Fixture("Application/objects-ace12.accdb"));
            Assert.IsType<AccessOpaqueValue>(document.Properties["ProjVer"]);
            Assert.Contains(document.Diagnostics, x => x.Code == "access.properties.opaque-value");
            AccessDesignerNode root = document.Forms["FixtureForm"].Definition!;
            Assert.Contains(root.Properties, x => x.Payload.Length == 0 && x.Value is AccessOpaqueValue);
            byte[] bytes = document.Forms["FixtureForm"].Streams.First(x => x.Path.EndsWith("Blob")).Payload.ToBytes(); bytes[0] = 0;
            Assert.Equal(21, document.Forms["FixtureForm"].Streams.First(x => x.Path.EndsWith("Blob")).Payload.ToBytes()[0]);
            Assert.Throws<NotSupportedException>(() => document.Tables.Add("CannotEditOpaqueSource"));
        }

        [Fact]
        public void RollbackRestoresChangeJournalAndStableObjectIdentity() {
            using AccessDocument document = AccessDocument.Create(); AccessTable table = document.Tables.Add("Journal"); table.Columns.Add("Id", AccessDataType.Int32);
            long revision = document.Revision; AccessChange[] before = document.ChangeJournal.ToArray();
            using (document.BeginUpdate()) { table.AppendRow(new AccessRowValues { ["Id"] = 1 }); Assert.Equal(table.Id, document.ChangeJournal.Last().ObjectId); Assert.Equal("row.append", document.ChangeJournal.Last().Operation); }
            Assert.Equal(revision, document.Revision); Assert.Equal(before, document.ChangeJournal); Assert.Equal(0, table.RowCount);
        }

        [Theory]
        [InlineData("Designer/designer-jet4.mdb")]
        [InlineData("Designer/designer-ace12.accdb")]
        public void InvalidApplicationDirectoryNameKeepsObjectsAndNativeBytesPreserveOnly(string name) {
            byte[] bytes = File.ReadAllBytes(Fixture(name));
            byte[] directory;
            using (AccessDocument original = AccessDocument.Load(new MemoryStream(bytes))) {
                directory = original.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes();
                Assert.NotNull(original.Forms["BoundForm1"].StoragePath);
            }
            int match = FindUniquePayload(bytes, directory);
            Assert.Equal(4, directory[4]);
            // The first UTF-16 character follows the four-byte directory prefix and entry header.
            bytes[match + 6] = 0; bytes[match + 7] = 0xD8;
            directory[6] = 0; directory[7] = 0xD8;
            using MemoryStream input = new MemoryStream(bytes);
            using AccessDocument document = AccessDocument.Load(input);
            Assert.Equal(2, document.Forms.Count);
            Assert.All(document.Forms, form => {
                Assert.Null(form.StoragePath); Assert.Null(form.Definition); Assert.Empty(form.Streams);
                Assert.Contains(form.Diagnostics, x => x.Code == "access.application.preserve-only");
            });
            Assert.Equal(directory, document.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes());
            Assert.NotNull(document.Reports["BoundReport"].StoragePath);
            Assert.Single(document.Macros["AutoExec"].Definition!.Actions, AccessMacroAction.StopMacro);
            Assert.Contains("Zażółć", Assert.Single(document.VbaProject.Modules).Source);
            Assert.True(document.Tables["Contacts"].RowCount > 0);
            using MemoryStream output = new MemoryStream(); document.Save(output);
            Assert.Equal(bytes, output.ToArray());
            AssertUnrelatedApplicationEdits(document, bytes, name.EndsWith("accdb"));
        }

        [Theory]
        [InlineData("Designer/designer-jet4.mdb")]
        [InlineData("Designer/designer-ace12.accdb")]
        public void AliasedApplicationSlotsKeepTheirGroupPreserveOnly(string name) {
            byte[] bytes = File.ReadAllBytes(Fixture(name)); byte[] directory;
            using (AccessDocument original = AccessDocument.Load(new MemoryStream(bytes)))
                directory = original.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes();
            int match = FindUniquePayload(bytes, directory), offset = 4;
            int firstSlot = BitConverter.ToInt32(directory, offset + 2 + directory[offset + 1] - 4);
            offset += 2 + directory[offset + 1]; int secondSlot = offset + 2 + directory[offset + 1] - 4;
            Assert.NotEqual(firstSlot, BitConverter.ToInt32(directory, secondSlot));
            Array.Copy(BitConverter.GetBytes(firstSlot), 0, bytes, match + secondSlot, 4);
            Array.Copy(BitConverter.GetBytes(firstSlot), 0, directory, secondSlot, 4);
            using MemoryStream input = new MemoryStream(bytes); using AccessDocument document = AccessDocument.Load(input);
            Assert.Equal(2, document.Forms.Count);
            var assessment = document.AssessSave(name.EndsWith("accdb") ? "copy.mdb" : "copy.accdb");
            Assert.All(document.Forms, form => {
                Assert.Null(form.StoragePath);
                Assert.Null(form.Definition);
                Assert.Empty(form.Streams);
                Assert.Contains(assessment.Diagnostics, d => d.Location == form.Id.ToString() &&
                    d.Code == "access.conversion.blocked.opaque-designer" && d.LossKind == OfficeConversionLossKind.Unassessed);
                Assert.Throws<NotSupportedException>(() => form.Caption = "Unavailable");
            });
            Assert.Equal(directory, document.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes());
            Assert.NotNull(document.Reports["BoundReport"].StoragePath); Assert.Single(document.Macros["AutoExec"].Definition!.Actions, AccessMacroAction.StopMacro);
            Assert.Contains("Zażółć", Assert.Single(document.VbaProject.Modules).Source);
            using MemoryStream output = new MemoryStream(); document.Save(output); Assert.Equal(bytes, output.ToArray());
            AssertUnrelatedApplicationEdits(document, bytes, name.EndsWith("accdb"));
        }

        private static void AssertUnrelatedApplicationEdits(AccessDocument document, byte[] original, bool events) {
            var forms = document.Forms.ToArray(); var directory = document.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes();
            Assert.Throws<NotSupportedException>(() => forms[0].CodeBehind("Public Const Rejected As Long = 1\r\n"));
            using (MemoryStream unchanged = new MemoryStream()) { document.Save(unchanged); Assert.Equal(original, unchanged.ToArray()); }
            OfficeVbaProject project = document.GetVbaProject(); project.AddModule("PreservedEdit", "Public Const Inert As Long = 77\r\n");
            var report = document.Reports["BoundReport"]; var reportStreams = report.Streams; var reportDefinition = report.Definition;
            using (document.BeginUpdate()) {
                document.SetVbaProject(project); report.CodeBehind("Public Const RolledBack As Long = 1\r\n");
                if (events) report.SetEventBinding(AccessEventKind.Open, "=Len(\"rollback\")");
            }
            using (MemoryStream unchanged = new MemoryStream()) { document.Save(unchanged); Assert.Equal(original, unchanged.ToArray()); }
            Assert.Same(reportStreams, report.Streams); Assert.Same(reportDefinition, report.Definition); Assert.False(document.IsModified);
            document.SetVbaProject(project);
            project.SetModuleSource("PreservedEdit", "Public Const Inert As Long = 78\r\n"); document.SetVbaProject(project);
            document.Reports["BoundReport"].CodeBehind("Public Const InertReport As Long = 79\r\n");
            if (events) document.Reports["BoundReport"].SetEventBinding(AccessEventKind.Open, "=Len(\"inert\")");
            Assert.Equal(forms, document.Forms.ToArray());
            Assert.All(forms, form => { Assert.Null(form.StoragePath); Assert.Null(form.Definition); Assert.Empty(form.Streams); Assert.All(form.Diagnostics, x => Assert.Equal(form.Id.ToString(), x.Location)); });
            Assert.Equal(directory, document.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes());
            using MemoryStream saved = new MemoryStream(); document.Save(saved);
            using AccessDocument reopened = AccessDocument.Load(new MemoryStream(saved.ToArray()));
            Assert.Contains("Inert As Long = 78", reopened.GetVbaProject().GetModule("PreservedEdit").Source);
            Assert.Contains("InertReport", reopened.GetVbaProject().GetModule("Report_BoundReport").Source);
            Assert.Equal(directory, reopened.ApplicationStreams.Single(x => x.Path == "Forms/\u0003DirData").Payload.ToBytes());
        }
        [Fact]
        public void DesignerParsingConsumesTheAggregateMetadataAllowance() {
            string file = Fixture("Designer/designer-ace12.accdb");
            using AccessDocument catalog = AccessDocument.Load(file, new AccessLoadOptions { MaxMetadataBytes = 44_000, DecodeApplicationObjects = false });
            Assert.True(catalog.Tables["Contacts"].RowCount > 0);
            OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => AccessDocument.Load(file, new AccessLoadOptions { MaxMetadataBytes = 44_000 }));
            Assert.Contains("MaxMetadataBytes", error.Message);
            Assert.Equal("MaxMetadataBytes", error.LimitName);
        }
        [Fact]
        public void InvalidDesignerTextKeepsThePropertyOpaqueAndOtherDesignerMetadataReadable() {
            byte[] bytes = File.ReadAllBytes(Fixture("Designer/designer-ace12.accdb"));
            byte[] caption;
            using (AccessDocument original = AccessDocument.Load(new MemoryStream(bytes))) {
                caption = original.Forms["BoundForm1"].Definition!.Properties.Single(x => Equals(x.Value, "Synthetic form 1")).Payload.ToBytes();
            }
            int match = FindUniquePayload(bytes, caption);
            bytes[match] = 0; bytes[match + 1] = 0xD8;
            caption[0] = 0; caption[1] = 0xD8;
            using MemoryStream input = new MemoryStream(bytes);
            using AccessDocument document = AccessDocument.Load(input);
            AccessDesignerNode definition = Assert.IsType<AccessDesignerNode>(document.Forms["BoundForm1"].Definition);
            Assert.Null(definition.Caption); Assert.Equal("Contacts", definition.RecordSource);
            AccessDesignerProperty property = Assert.Single(definition.Properties, x => x.Payload.ToBytes().SequenceEqual(caption));
            Assert.IsType<AccessOpaqueValue>(property.Value);
            Assert.Equal("Synthetic form 2", document.Forms["BoundForm2"].Definition!.Caption);
            using MemoryStream output = new MemoryStream(); document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Fact]
        public void TableDataMacrosFollowTheTableThroughEditsRollbackAndReopen() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var contacts = document.Tables["Contacts"];
            var groups = document.Tables["Groups"];
            var original = Assert.Single(document.DataMacros);
            var prior = original.CatalogEntry.NativePayloads["LvExtra"];
            using (document.BeginUpdate()) {
                contacts.SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.Comment("Discard"));
                groups.SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.SetLocalVariable("BatchSize", 2));
                Assert.Equal(2, document.DataMacros.Count);
            }
            Assert.Same(original, Assert.Single(document.DataMacros));
            Assert.Same(prior, original.CatalogEntry.NativePayloads["LvExtra"]);
            Assert.False(document.Catalog["Groups"].NativePayloads.ContainsKey("LvExtra"));
            contacts.SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.Comment("One & two\n< three"));
            groups.SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.SetLocalVariable("BatchSize", 12));
            groups.SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.SetLocalVariable("BatchSize", 15));
            Assert.Throws<NotSupportedException>(() => contacts.EditRows(new[] {
                AccessRowEdit.Update(1, new AccessRowValues { ["DisplayName"] = "Unsafe" })
            }));
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            Assert.Equal(2, reopened.DataMacros.Count);
            var edited = reopened.DataMacros.Single(x => x.CatalogEntry == reopened.Catalog["Contacts"]);
            Assert.Equal("AfterInsert", edited.Event.ToString());
            Assert.Contains("One &amp; two\r\n&lt; three", edited.Xml);
            Assert.Equal("One & two\n< three", Assert.IsType<AccessDataMacroComment>(Assert.Single(edited.Statements!)).Text);
            var assignment = Assert.IsType<AccessDataMacroAssignment<int>>(Assert.Single(reopened.DataMacros.Single(x => x.CatalogEntry == reopened.Catalog["Groups"]).Statements!));
            Assert.Equal("BatchSize", assignment.VariableName);
            Assert.Equal(15, assignment.Value);
            Assert.Equal(document.Catalog["Groups"].NativePayloads["LvExtra"].ToBytes(),
                reopened.Catalog["Groups"].NativePayloads["LvExtra"].ToBytes());
        }

        [Fact]
        public void RemovingTableEventsPreservesSiblingsAndRestoresAnAbsentCatalogField() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var contacts = document.Tables["Contacts"];
            var original = Assert.Single(document.DataMacros);
            var baseline = document.Catalog["Contacts"].NativePayloads["LvExtra"].ToBytes();
            Assert.Throws<KeyNotFoundException>(() => contacts.RemoveDataMacro(AccessDataMacroEvent.BeforeDelete));
            Assert.Throws<ArgumentNullException>(() => contacts.SetDataMacro(AccessDataMacroEvent.AfterInsert, null!));
            Assert.False(document.IsModified);
            using (document.BeginUpdate()) {
                contacts.RemoveDataMacro(AccessDataMacroEvent.AfterInsert);
                Assert.Empty(document.DataMacros);
                Assert.False(document.Catalog["Contacts"].NativePayloads.ContainsKey("LvExtra"));
            }
            Assert.Same(original, Assert.Single(document.DataMacros));
            Assert.Equal(baseline, document.Catalog["Contacts"].NativePayloads["LvExtra"].ToBytes());
            contacts.SetDataMacro(AccessDataMacroEvent.BeforeChange, AccessDataMacroStatement.Comment("Remove this"));
            contacts.SetDataMacro(AccessDataMacroEvent.AfterDelete, AccessDataMacroStatement.Comment("Retain this"));
            var retained = document.DataMacros.Last();
            contacts.RemoveDataMacro(AccessDataMacroEvent.BeforeChange);
            Assert.Same(original, document.DataMacros[0]);
            Assert.Same(retained, document.DataMacros[1]);
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Equal(new[] { original.Xml, retained.Xml }, copy.DataMacros.Select(m => m.Xml));
            copy.Tables["Contacts"].RemoveDataMacro(AccessDataMacroEvent.AfterDelete);
            Assert.Equal(baseline, copy.Catalog["Contacts"].NativePayloads["LvExtra"].ToBytes());
            copy.Tables["Contacts"].RemoveDataMacro(AccessDataMacroEvent.AfterInsert);
            using var cleared = new MemoryStream();
            copy.Save(cleared);
            cleared.Position = 0;
            using var reopened = AccessDocument.Load(cleared);
            Assert.Empty(reopened.DataMacros);
            Assert.False(reopened.Catalog["Contacts"].NativePayloads.ContainsKey("LvExtra"));
            reopened.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.AfterUpdate, AccessDataMacroStatement.Comment("New"));
            Assert.Equal("AfterUpdate", Assert.Single(reopened.DataMacros).Event.ToString());
        }

        [Fact]
        public void TableEventEditsRetainTheirSiblingsAndNativeOrder() {
            using var document = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var groups = document.Tables["Groups"];
            var comment = AccessDataMacroStatement.Comment("Keep <this> & that");
            groups.SetDataMacro(AccessDataMacroEvent.AfterUpdate, comment);
            groups.SetDataMacro(AccessDataMacroEvent.AfterInsert, comment);
            groups.SetDataMacro(AccessDataMacroEvent.AfterDelete, comment);
            groups.SetDataMacro(AccessDataMacroEvent.BeforeChange, AccessDataMacroStatement.SetLocalVariable("Units", 3));
            groups.SetDataMacro(AccessDataMacroEvent.BeforeDelete, comment);
            var events = document.DataMacros.Where(m => m.CatalogEntry.Name == "Groups").ToArray();
            Assert.Throws<ArgumentOutOfRangeException>(() => groups.SetDataMacro((AccessDataMacroEvent)999, comment));
            groups.SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.SetLocalVariable("BatchSize", 24));
            using var stream = new MemoryStream();
            document.Save(stream);
            using var reopened = AccessDocument.Load(stream);
            var saved = reopened.DataMacros.Where(m => m.CatalogEntry.Name == "Groups").ToArray();
            Assert.Equal(new[] { "AfterUpdate", "AfterInsert", "AfterDelete", "BeforeChange", "BeforeDelete" },
                saved.Select(m => m.Event.ToString()));
            Assert.Equal(AccessDataMacroEvent.BeforeChange, saved[3].Event);
            Assert.Equal("ValidateUpdate", saved[3].NativePropertyName);
            Assert.Equal(3, Assert.IsType<AccessDataMacroAssignment<int>>(Assert.Single(saved[3].Statements!)).Value);
            Assert.Equal(AccessDataMacroEvent.BeforeDelete, saved[4].Event);
            Assert.Equal("ValidateDelete", saved[4].NativePropertyName);
            Assert.Equal(comment.Text, Assert.IsType<AccessDataMacroComment>(Assert.Single(saved[4].Statements!)).Text);
            Assert.Equal(events[0].Xml, saved[0].Xml);
            Assert.Equal(events[2].Xml, saved[2].Xml);
            Assert.Equal(24, Assert.IsType<AccessDataMacroAssignment<int>>(Assert.Single(saved[1].Statements!)).Value);
        }

        [Theory]
        [InlineData(AccessComparison.NotEqual, "&lt;&gt;")]
        [InlineData(AccessComparison.LessThan, "&lt;")]
        [InlineData(AccessComparison.LessThanOrEqual, "&lt;=")]
        [InlineData(AccessComparison.GreaterThan, "&gt;")]
        [InlineData(AccessComparison.GreaterThanOrEqual, "&gt;=")]
        public void TableValidationRetainsTheOperatorAndSignedBoundary(AccessComparison comparison, string symbol) {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            source.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeDelete,
                AccessDataMacroStatement.If("Id", comparison, int.MinValue, AccessDataMacroStatement.RaiseError(5102)));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var reopened = AccessDocument.Load(buffer);
            var definition = reopened.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeDelete);
            Assert.Contains("<Condition>[Id]" + symbol + "-2147483648</Condition>", definition.Xml);
            var condition = Assert.IsType<AccessDataMacroComparison<int>>(Assert.Single(definition.Statements!));
            Assert.Equal(comparison, condition.Comparison);
            Assert.Equal(int.MinValue, condition.Value);
        }

        [Theory]
        [InlineData(AccessDataMacroEvent.BeforeChange)]
        [InlineData(AccessDataMacroEvent.BeforeDelete)]
        public void FieldAssignmentsBindToTheEventTableAndStayDistinctFromQuotedText(AccessDataMacroEvent tableEvent) {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var contacts = source.Tables["Contacts"];
            var assignment = AccessDataMacroStatement.SetLocalVariableFromField("CurrentId", "Id");
            var branch = AccessDataMacroStatement.IfNull("GroupId", assignment);
            Assert.Throws<ArgumentException>(() => AccessDataMacroStatement.SetLocalVariableFromField("Var", "Id]+[GroupId"));
            Assert.Throws<ArgumentException>(() => contacts.SetDataMacro(AccessDataMacroEvent.AfterDelete, assignment));
            Assert.Throws<ArgumentException>(() => contacts.SetDataMacro(tableEvent, branch.Else(
                AccessDataMacroStatement.SetLocalVariableFromField("Title", "Missing"))));
            Assert.False(source.IsModified);

            contacts.SetDataMacro(tableEvent, AccessDataMacroStatement.SetLocalVariable("Literal", "[Id]"),
                branch.Else(AccessDataMacroStatement.SetLocalVariableFromField("Title", "DisplayName")));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            using var copy = AccessDocument.Load(buffer);
            var macro = copy.DataMacros.Single(m => m.Event == tableEvent && m.CatalogEntry == copy.Catalog["Contacts"]);
            Assert.Contains(">CurrentId</Argument><Argument Name=\"Value\">[Id]</Argument>", macro.Xml);
            Assert.Equal("[Id]", Assert.IsType<AccessDataMacroAssignment<string>>(macro.Statements![0]).Value);
            var test = Assert.IsType<AccessDataMacroNullCheck>(macro.Statements[1]);
            var field = Assert.IsType<AccessDataMacroFieldAssignment>(Assert.Single(test.Statements));
            Assert.Equal("CurrentId", field.VariableName);
            Assert.Equal("Id", field.FieldName);
            Assert.Equal("DisplayName", Assert.IsType<AccessDataMacroFieldAssignment>(Assert.Single(test.ElseStatements)).FieldName);

            var bytes = buffer.ToArray();
            var unicode = System.Text.Encoding.Unicode;
            int offset = FindUniquePayload(bytes, unicode.GetBytes(">[DisplayName]</Argument>"));
            unicode.GetBytes(">[UnknownName]</Argument>").CopyTo(bytes, offset);
            using var unresolved = AccessDocument.Load(new MemoryStream(bytes));
            Assert.Throws<NotSupportedException>(() => unresolved.Tables["Contacts"].SetDataMacro(tableEvent, assignment));
            Assert.False(unresolved.IsModified);
        }

        [Fact]
        public void LocalAssignmentsPreserveLiteralTypesAndRejectExpressionEdits() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            const string literal = "=A & <B> \"Łódź\"";
            Assert.Throws<ArgumentException>(() => AccessDataMacroStatement.SetLocalVariable("Title", "A\nB"));
            Assert.Throws<ArgumentException>(() => AccessDataMacroStatement.SetLocalVariable("Title", new string('A', 256)));
            source.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.AfterInsert,
                AccessDataMacroStatement.SetLocalVariable("Title", literal),
                AccessDataMacroStatement.SetLocalVariable("Blank", ""),
                AccessDataMacroStatement.SetLocalVariable("TextFlag", "True"),
                AccessDataMacroStatement.SetLocalVariable("Flag", true),
                AccessDataMacroStatement.SetLocalVariable("Other", false));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            using var copy = AccessDocument.Load(buffer);
            var definition = copy.DataMacros.Single(x => x.CatalogEntry == copy.Catalog["Groups"]);
            var body = definition.Statements!;
            Assert.Equal(5, body.Count);
            var title = Assert.IsType<AccessDataMacroAssignment<string>>(body[0]);
            Assert.Equal("Title", title.VariableName);
            Assert.Equal(literal, title.Value);
            Assert.Equal("", Assert.IsType<AccessDataMacroAssignment<string>>(body[1]).Value);
            Assert.Equal("True", Assert.IsType<AccessDataMacroAssignment<string>>(body[2]).Value);
            Assert.True(Assert.IsType<AccessDataMacroAssignment<bool>>(body[3]).Value);
            Assert.False(Assert.IsType<AccessDataMacroAssignment<bool>>(body[4]).Value);

            var bytes = buffer.ToArray();
            var encoding = System.Text.Encoding.Unicode;
            int offset = FindUniquePayload(bytes, encoding.GetBytes(">False</Argument>"));
            encoding.GetBytes(">Now()</Argument>").CopyTo(bytes, offset);
            using var unknown = AccessDocument.Load(new MemoryStream(bytes));
            var opaque = unknown.DataMacros.Single(x => x.CatalogEntry == unknown.Catalog["Groups"]);
            Assert.Contains(">Now()</Argument>", opaque.Xml);
            Assert.Null(opaque.Statements);
            Assert.Throws<NotSupportedException>(() => unknown.Tables["Groups"].SetDataMacro(
                AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.Comment("Replacement")));
        }

        [Fact]
        public void YesNoValidationRetainsTypedBranchesAndRejectsMismatchedFields() {
            using var source = AccessDocument.Load(Fixture("DataMacros/flags.accdb"));
            var table = source.Tables["Groups"];
            var error = AccessDataMacroStatement.RaiseError(5103, "Inactive group");
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                AccessDataMacroStatement.If("Active", AccessComparison.GreaterThan, false, error));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Id", AccessComparison.Equal, true, error)));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Active", AccessComparison.Equal, "True", error)));
            Assert.False(source.IsModified);

            table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Active", AccessComparison.Equal, false, error)
                    .Else(AccessDataMacroStatement.If("Active", AccessComparison.NotEqual, true,
                        AccessDataMacroStatement.Comment("Review"))));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var macro = Assert.Single(copy.DataMacros);
            Assert.Equal(AccessDataMacroEvent.BeforeChange, macro.Event);
            var rule = Assert.IsType<AccessDataMacroComparison<bool>>(Assert.Single(macro.Statements!));
            Assert.Equal("Active", rule.FieldName);
            Assert.False(rule.Value);
            Assert.Equal(5103, Assert.IsType<AccessDataMacroError>(Assert.Single(rule.Statements)).Number);
            var nested = Assert.IsType<AccessDataMacroComparison<bool>>(Assert.Single(rule.ElseStatements));
            Assert.True(nested.Value);
            Assert.Equal(AccessComparison.NotEqual, nested.Comparison);
            Assert.Equal("Review", Assert.IsType<AccessDataMacroComment>(Assert.Single(nested.Statements)).Text);
        }

        [Fact]
        public void TableValidationDistinguishesNullEmptyAndQuotedTextWithoutEvaluatingIt() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var table = source.Tables["Groups"];
            var error = AccessDataMacroStatement.RaiseError(5102, "Supply a label");
            const string literal = "=A & <B> \"Łódź\"";
            var validation = AccessDataMacroStatement.IfNull("Label", error)
                .Else(AccessDataMacroStatement.If("Label", AccessComparison.Equal, string.Empty, error)
                    .Else(AccessDataMacroStatement.If("Label", AccessComparison.NotEqual, literal,
                        AccessDataMacroStatement.Comment("Different label"))));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.AfterInsert, validation));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.IfNull("Id", error).Else(AccessDataMacroStatement.IfNull("Missing", error))));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Id", AccessComparison.Equal, "1", error)));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                AccessDataMacroStatement.If("Label", AccessComparison.GreaterThan, "1", error));
            Assert.Throws<ArgumentException>(() =>
                AccessDataMacroStatement.If("Label", AccessComparison.Equal, new string('x', 256), error));
            Assert.False(source.IsModified);
            table.SetDataMacro(AccessDataMacroEvent.BeforeChange, validation);
            using var buffer = new MemoryStream();
            source.Save(buffer);
            using var copy = AccessDocument.Load(buffer);
            var macro = copy.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange);
            Assert.Contains("<Condition>IsNull([Label])</Condition>", macro.Xml);
            Assert.Contains("<Condition>[Label]&lt;&gt;\"=A &amp; &lt;B&gt; \"\"Łódź\"\"\"</Condition>", macro.Xml);
            var missing = Assert.IsType<AccessDataMacroNullCheck>(Assert.Single(macro.Statements!));
            Assert.Equal("Label", missing.FieldName);
            Assert.Equal(5102, Assert.IsType<AccessDataMacroError>(Assert.Single(missing.Statements)).Number);
            var empty = Assert.IsType<AccessDataMacroComparison<string>>(Assert.Single(missing.ElseStatements));
            Assert.Equal(string.Empty, empty.Value);
            var text = Assert.IsType<AccessDataMacroComparison<string>>(Assert.Single(empty.ElseStatements));
            Assert.Equal(AccessComparison.NotEqual, text.Comparison);
            Assert.Equal(literal, text.Value);

            // An unescaped quote would turn the literal into an expression.
            var bytes = buffer.ToArray();
            int offset = FindUniquePayload(bytes, System.Text.Encoding.Unicode.GetBytes("=A &amp;"));
            bytes[offset + 2] = (byte)'\"';
            using var unknown = AccessDocument.Load(new MemoryStream(bytes));
            Assert.Null(unknown.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange).Statements);
            Assert.Throws<NotSupportedException>(() =>
                unknown.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange, validation));
        }

        [Fact]
        public void DataMacroFieldReferencesRejectCalculatedValuesBeforeWriting() {
            using var source = AccessDocument.Load(Fixture("DataMacros/flags.accdb"));
            var table = source.Tables["Calculated"];
            var note = AccessDataMacroStatement.Comment("Review");
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.SetLocalVariableFromField("CurrentValue", "Value")));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeDelete,
                AccessDataMacroStatement.IfNull("TextValue", note)));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.IfFields("Id", AccessComparison.Equal, "Value", note)));
            Assert.False(source.IsModified);
            Assert.Empty(source.DataMacros);
        }

        [Fact]
        public void DataMacroAmountsKeepTheirTypeAcrossEventsAndNestedAssignments() {
            using var source = AccessDocument.Load(Fixture("DataMacros/flags.accdb"));
            var table = source.Tables["Groups"];
            AccessDataMacroAssignment<decimal> Set(decimal value) => AccessDataMacroStatement.SetLocalVariable("Limit", value);
            foreach (decimal value in new[] { -922337203685477.5809m, 922337203685477.5808m, 0.00001m })
                Assert.Throws<ArgumentOutOfRangeException>(() => Set(value));
            table.SetDataMacro(AccessDataMacroEvent.AfterInsert,
                AccessDataMacroStatement.SetLocalVariable("Copies", 10), Set(10m),
                AccessDataMacroStatement.SetLocalVariable("Label", "10.0000"),
                AccessDataMacroStatement.SetLocalVariable("Delta", -0.0001m));
            table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Cost", AccessComparison.LessThan, 0m, Set(-922337203685477.5808m))
                    .Else(Set(922337203685477.5807m)));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var events = copy.DataMacros.ToDictionary(m => m.Event!.Value, m => m.Statements!);
            decimal Amount(AccessDataMacroStatement s) => Assert.IsType<AccessDataMacroAssignment<decimal>>(s).Value;
            Assert.Collection(events[AccessDataMacroEvent.AfterInsert],
                s => Assert.Equal(10, Assert.IsType<AccessDataMacroAssignment<int>>(s).Value),
                s => Assert.Equal(10m, Amount(s)),
                s => Assert.Equal("10.0000", Assert.IsType<AccessDataMacroAssignment<string>>(s).Value),
                s => Assert.Equal(-0.0001m, Amount(s)));
            var branch = Assert.IsType<AccessDataMacroComparison<decimal>>(Assert.Single(events[AccessDataMacroEvent.BeforeChange]));
            Assert.Equal(-922337203685477.5808m, Amount(Assert.Single(branch.Statements)));
            Assert.Equal(922337203685477.5807m, Amount(Assert.Single(branch.ElseStatements)));
        }

        [Fact]
        public void DataMacroCurrencyThresholdsRetainPrecisionAndRejectLossyOrMismatchedValues() {
            using var source = AccessDocument.Load(Fixture("DataMacros/flags.accdb"));
            var table = source.Tables["Groups"];
            var error = AccessDataMacroStatement.RaiseError(5108, "Outside budget");
            AccessDataMacroComparison<decimal> Limit(string field, decimal value) =>
                AccessDataMacroStatement.If(field, AccessComparison.LessThan, value, error);
            Assert.Throws<ArgumentOutOfRangeException>(() => Limit("Cost", 0.00001m));
            Assert.Throws<ArgumentOutOfRangeException>(() => Limit("Cost", 922337203685477.5808m));
            Assert.Throws<ArgumentOutOfRangeException>(() => Limit("Cost", -922337203685477.5809m));
            foreach (string field in new[] { "Quantity", "Reading", "Distance", "DisplayName", "Absent" })
                Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange, Limit(field, 1m)));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.AfterInsert, Limit("Cost", 0m)));
            Assert.False(source.IsModified);

            var limits = new[] { -922337203685477.5808m, -0.0001m, 0m, 12.50m, 922337203685477.5807m };
            table.SetDataMacro(AccessDataMacroEvent.BeforeDelete, Limit("Budget", 10m));
            table.SetDataMacro(AccessDataMacroEvent.BeforeChange, limits.Select(v => Limit("Cost", v)).ToArray());
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var rules = copy.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange).Statements!;
            Assert.Equal(limits, rules.Select(r => Assert.IsType<AccessDataMacroComparison<decimal>>(r).Value));
            copy.Tables["Groups"].RemoveDataMacro(AccessDataMacroEvent.BeforeChange);
            var retained = Assert.Single(copy.DataMacros).Statements!;
            Assert.Equal(10m, Assert.IsType<AccessDataMacroComparison<decimal>>(Assert.Single(retained)).Value);
        }

        [Theory]
        [InlineData("StartAt", "EndAt")]
        [InlineData("Cost", "Budget")]
        [InlineData("Reading", "TargetReading")]
        [InlineData("Distance", "MaxDistance")]
        [InlineData("LevelCode", "Quantity")]
        [InlineData("Quantity", "Id")]
        public void DataMacroRangeChecksRetainFieldAssignmentsAndRejectMixedOperands(string lower, string upper) {
            using var source = AccessDocument.Load(Fixture("DataMacros/flags.accdb"));
            var table = source.Tables["Groups"];
            var error = AccessDataMacroStatement.RaiseError(5107, "Invalid range");
            var assignment = AccessDataMacroStatement.SetLocalVariableFromField("StoredValue", lower);
            var range = AccessDataMacroStatement.IfFields(lower, AccessComparison.GreaterThan, upper, error);
            var check = AccessDataMacroStatement.IfNull(lower, error).Else(range.Else(assignment));
            var wrong = lower == "StartAt" ? "Budget" : "StartAt";
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                range.Else(AccessDataMacroStatement.IfFields(lower, AccessComparison.Equal, wrong, error))));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.AfterInsert, assignment));
            Assert.False(source.IsModified);
            using (source.BeginUpdate()) {
                table.SetDataMacro(AccessDataMacroEvent.BeforeChange, check);
                Assert.Contains(source.DataMacros, m => m.Event == AccessDataMacroEvent.BeforeChange);
            }
            Assert.False(source.IsModified);
            table.SetDataMacro(AccessDataMacroEvent.BeforeDelete, check);
            table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("LevelCode", AccessComparison.LessThan, 2, error),
                AccessDataMacroStatement.If("Quantity", AccessComparison.GreaterThan, 500, error));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var body = copy.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeDelete).Statements!;
            var missing = Assert.IsType<AccessDataMacroNullCheck>(Assert.Single(body));
            Assert.Equal(lower, missing.FieldName);
            var comparison = Assert.IsType<AccessDataMacroFieldComparison>(Assert.Single(missing.ElseStatements));
            Assert.Equal(upper, comparison.OtherFieldName);
            Assert.Equal(AccessComparison.GreaterThan, comparison.Comparison);
            var retained = Assert.IsType<AccessDataMacroFieldAssignment>(Assert.Single(comparison.ElseStatements));
            Assert.Equal(lower, retained.FieldName);
            Assert.Equal("StoredValue", retained.VariableName);
            copy.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeDelete, assignment);
            Assert.Equal(2, copy.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange).Statements!.Count);
        }

        [Fact]
        public void DataMacroEqualityBindsBothFieldsAndPreservesNestedTypes() {
            using var source = AccessDocument.Load(Fixture("DataMacros/flags.accdb"));
            var table = source.Tables["Groups"];
            var note = AccessDataMacroStatement.Comment("Review");
            var rule = AccessDataMacroStatement.IfFields("Active", AccessComparison.Equal, "Approved", note);
            foreach (var invalid in new[] {
                AccessDataMacroStatement.IfFields("Active", AccessComparison.Equal, "DisplayName", note),
                AccessDataMacroStatement.IfFields("Approved", AccessComparison.LessThan, "Active", note),
                AccessDataMacroStatement.IfFields("DisplayName", AccessComparison.GreaterThan, "ExpectedName", note)
            }) {
                Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange, rule.Else(invalid)));
            }
            Assert.False(source.IsModified);

            table.SetDataMacro(AccessDataMacroEvent.BeforeChange, rule.Else(
                AccessDataMacroStatement.IfFields("DisplayName", AccessComparison.NotEqual, "ExpectedName",
                    AccessDataMacroStatement.RaiseError(5105))));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            using var copy = AccessDocument.Load(buffer);
            var macro = Assert.Single(copy.DataMacros);
            Assert.Contains("<Condition>[Active]=[Approved]</Condition>", macro.Xml);
            Assert.Contains("<Condition>[DisplayName]&lt;&gt;[ExpectedName]</Condition>", macro.Xml);
            var outer = Assert.IsType<AccessDataMacroFieldComparison>(Assert.Single(macro.Statements!));
            var nested = Assert.IsType<AccessDataMacroFieldComparison>(Assert.Single(outer.ElseStatements));
            Assert.Equal("ExpectedName", nested.OtherFieldName);
            Assert.Equal(AccessComparison.NotEqual, nested.Comparison);
            Assert.Equal(5105, Assert.IsType<AccessDataMacroError>(Assert.Single(nested.Statements)).Number);
            copy.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.IfFields("ExpectedName", AccessComparison.Equal, "DisplayName", note));
            Assert.Contains("<Condition>[ExpectedName]=[DisplayName]</Condition>", Assert.Single(copy.DataMacros).Xml);
        }

        [Fact]
        public void DataMacroFieldComparisonsRetainOperandOrderAndProtectUnknownBindings() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var contacts = source.Tables["Contacts"];
            var note = AccessDataMacroStatement.Comment("Review");
            var rule = AccessDataMacroStatement.IfFields("GroupId", AccessComparison.LessThan, "Id", note);
            Assert.Throws<ArgumentException>(() => contacts.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                rule.Else(AccessDataMacroStatement.IfFields("Id", AccessComparison.Equal, "DisplayName", note))));
            Assert.Throws<ArgumentException>(() => contacts.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                rule.Else(AccessDataMacroStatement.IfFields("Id", AccessComparison.Equal, "Missing", note))));
            Assert.Throws<ArgumentException>(() => AccessDataMacroStatement.IfFields("Id", AccessComparison.Equal, "Id]+[Id", note));
            Assert.False(source.IsModified);

            contacts.SetDataMacro(AccessDataMacroEvent.BeforeChange, rule.Else(
                AccessDataMacroStatement.IfFields("Id", AccessComparison.NotEqual, "GroupId", AccessDataMacroStatement.RaiseError(5104))));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            using var copy = AccessDocument.Load(buffer);
            var macro = copy.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange);
            Assert.Contains("<Condition>[GroupId]&lt;[Id]</Condition>", macro.Xml);
            var first = Assert.IsType<AccessDataMacroFieldComparison>(Assert.Single(macro.Statements!));
            Assert.Equal("GroupId", first.FieldName);
            Assert.Equal("Id", first.OtherFieldName);
            Assert.Equal(AccessComparison.LessThan, first.Comparison);
            var second = Assert.IsType<AccessDataMacroFieldComparison>(Assert.Single(first.ElseStatements));
            Assert.Equal("Id", second.FieldName);
            Assert.Equal("GroupId", second.OtherFieldName);
            Assert.Equal(AccessComparison.NotEqual, second.Comparison);
            Assert.Equal(5104, Assert.IsType<AccessDataMacroError>(Assert.Single(second.Statements)).Number);

            var bytes = buffer.ToArray();
            int offset = FindUniquePayload(bytes, System.Text.Encoding.Unicode.GetBytes("[Id]&lt;&gt;[GroupId]"));
            bytes[offset + System.Text.Encoding.Unicode.GetByteCount("[Id]&lt;&gt;[")] = (byte)'X';
            using var unknown = AccessDocument.Load(new MemoryStream(bytes));
            Assert.Throws<NotSupportedException>(() =>
                unknown.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.BeforeChange, note));
            Assert.False(unknown.IsModified);
        }

        [Fact]
        public void NestedDataMacrosPreserveBothBranchesAndLimitTheEntireEvent() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var table = source.Tables["Groups"];
            var note = AccessDataMacroStatement.Comment("End");
            var branch = AccessDataMacroStatement.If("Id", AccessComparison.Equal, 1, note);
            var alternatives = new AccessDataMacroStatement[] { AccessDataMacroStatement.SetLocalVariable("BatchSize", 7) };
            var rule = branch.Else(alternatives);
            alternatives[0] = note;
            Assert.Empty(branch.ElseStatements);
            Assert.Throws<InvalidOperationException>(() => rule.Else(note));
            var unknown = AccessDataMacroStatement.If("Missing", AccessComparison.Equal, 0, note);
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeDelete, branch.Else(unknown)));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Id", AccessComparison.Equal, 0, unknown).Else(note)));
            for (int i = 2; i <= 8; i++)
                rule = AccessDataMacroStatement.If("Id", AccessComparison.LessThan, i, note).Else(rule);
            Assert.Throws<ArgumentException>(() => branch.Else(rule));
            // Eight conditions, eight true branches and one final assignment use 17 statements.
            var full = Enumerable.Repeat<AccessDataMacroStatement>(note, 15).Concat(new[] { rule }).ToArray();
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeDelete,
                full.Concat(new[] { note }).ToArray()));
            Assert.Empty(source.ChangeJournal);
            table.SetDataMacro(AccessDataMacroEvent.BeforeDelete, full);
            using var stream = new MemoryStream();
            source.Save(stream);
            stream.Position = 0;
            using var copy = AccessDocument.Load(stream);
            var body = copy.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeDelete).Statements!;
            Assert.Equal(16, body.Count);
            var nested = Assert.IsType<AccessDataMacroComparison<int>>(body.Last());
            for (int i = 8; i >= 1; i--) {
                Assert.Equal(i, nested.Value);
                Assert.Equal("End", Assert.IsType<AccessDataMacroComment>(Assert.Single(nested.Statements)).Text);
                if (i > 1) nested = Assert.IsType<AccessDataMacroComparison<int>>(Assert.Single(nested.ElseStatements));
            }
            Assert.Equal(7, Assert.IsType<AccessDataMacroAssignment<int>>(Assert.Single(nested.ElseStatements)).Value);
        }

        [Fact]
        public void ConditionalErrorsRoundTripAsInertStatementsWithBoundedBodies() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var table = source.Tables["Groups"];
            var error = AccessDataMacroStatement.RaiseError(5101, "A & B < C");
            var actions = new AccessDataMacroStatement[] { AccessDataMacroStatement.Comment("Check"), error };
            Assert.Throws<ArgumentOutOfRangeException>(() => AccessDataMacroStatement.If("Id", (AccessComparison)99, 7, error));
            var rule = AccessDataMacroStatement.If("Id", AccessComparison.Equal, -7, actions);
            actions[1] = AccessDataMacroStatement.RaiseError(999);
            Assert.Throws<ArgumentException>(() => AccessDataMacroStatement.RaiseError(1, " =Now()"));
            Assert.Throws<ArgumentException>(() => rule.Else());
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.AfterInsert, rule));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Label", AccessComparison.Equal, 1, error)));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Missing", AccessComparison.Equal, 1, error)));
            Assert.Throws<ArgumentException>(() => table.SetDataMacro(AccessDataMacroEvent.BeforeChange,
                Enumerable.Repeat<AccessDataMacroStatement>(rule, 11).ToArray()));
            table.SetDataMacro(AccessDataMacroEvent.BeforeChange, rule);
            using var stream = new MemoryStream();
            source.Save(stream);
            stream.Position = 0;
            using var reopened = AccessDocument.Load(stream);
            var definition = reopened.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange);
            var condition = Assert.IsType<AccessDataMacroComparison<int>>(Assert.Single(definition.Statements!));
            Assert.Equal("Id", condition.FieldName);
            Assert.Equal(AccessComparison.Equal, condition.Comparison);
            Assert.Equal(-7, condition.Value);
            Assert.Equal("Check", Assert.IsType<AccessDataMacroComment>(condition.Statements[0]).Text);
            var actual = Assert.IsType<AccessDataMacroError>(condition.Statements[1]);
            Assert.Equal(5101, actual.Number);
            Assert.Equal("A & B < C", actual.Description);

            // An unsupported comparison must not be silently rewritten as equality.
            var bytes = stream.ToArray();
            int start = FindUniquePayload(bytes, System.Text.Encoding.Unicode.GetBytes("[Id]=-7"));
            bytes[start + 8] = (byte)'!';
            using var unknown = AccessDocument.Load(new MemoryStream(bytes));
            Assert.Null(unknown.DataMacros.Single(m => m.Event == AccessDataMacroEvent.BeforeChange).Statements);
            Assert.Throws<NotSupportedException>(() => unknown.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange, error));
            using var preserved = new MemoryStream();
            unknown.Save(preserved);
            Assert.Equal(bytes, preserved.ToArray());
        }

        [Fact]
        public void ConflictingTableEventAndXmlRemainOpaqueAndCannotBeOverwritten() {
            using var source = AccessDocument.Load(Fixture("Designer/designer-ace12.accdb"));
            var comment = AccessDataMacroStatement.Comment("Retain this definition");
            source.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange, comment);
            using var buffer = new MemoryStream();
            source.Save(buffer);
            var bytes = buffer.ToArray();
            var encoding = System.Text.Encoding.Unicode;
            int offset = FindUniquePayload(bytes, encoding.GetBytes("Event=\"BeforeChange\""));
            encoding.GetBytes("Event=\"BeforeDelete\"").CopyTo(bytes, offset);
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var conflict = document.DataMacros.Single(m => m.CatalogEntry.Name == "Groups");
            Assert.Equal(AccessDataMacroEvent.BeforeChange, conflict.Event);
            Assert.Null(conflict.Statements);
            Assert.Throws<NotSupportedException>(() => document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange, comment));
            using var output = new MemoryStream();
            document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Fact]
        public void AnUnrecognizedTableActionBlocksReplacementAndPreservesTheOriginal() {
            byte[] bytes = File.ReadAllBytes(Fixture("Designer/designer-ace12.accdb"));
            var opening = System.Text.Encoding.Unicode.GetBytes("<Comment>");
            var closing = System.Text.Encoding.Unicode.GetBytes("</Comment>");
            int start = FindUniquePayload(bytes, opening);
            int end = FindUniquePayload(bytes, closing);
            bytes[start + 2] = bytes[end + 4] = (byte)'X';
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var original = Assert.Single(document.DataMacros);
            Assert.Null(original.Statements);
            Assert.Contains("<Xomment>", original.Xml);
            Assert.Throws<NotSupportedException>(() => document.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.AfterInsert,
                AccessDataMacroStatement.Comment("Cannot replace an unknown statement")));
            Assert.Throws<NotSupportedException>(() => document.Tables["Contacts"].RemoveDataMacro(AccessDataMacroEvent.AfterInsert));
            using var output = new MemoryStream();
            document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Fact]
        public void InvalidDataMacroTextKeepsTheDatabaseReadableAndNativePayloadExact() {
            byte[] bytes = File.ReadAllBytes(Fixture("Designer/designer-ace12.accdb"));
            byte[] marker = System.Text.Encoding.Unicode.GetBytes("Inert synthetic data macro");
            int match = FindUniquePayload(bytes, marker);
            bytes[match] = 0; bytes[match + 1] = 0xD8;
            byte[] macroPayload;
            using (AccessDocument original = AccessDocument.Load(new MemoryStream(File.ReadAllBytes(Fixture("Designer/designer-ace12.accdb"))))) {
                macroPayload = original.Catalog["Contacts"].NativePayloads["LvExtra"].ToBytes();
            }
            int payloadMatch = FindUniquePayload(macroPayload, marker);
            macroPayload[payloadMatch] = 0; macroPayload[payloadMatch + 1] = 0xD8;
            using MemoryStream input = new MemoryStream(bytes);
            using AccessDocument document = AccessDocument.Load(input);
            Assert.Empty(document.DataMacros);
            Assert.Throws<NotSupportedException>(() => document.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.AfterInsert,
                AccessDataMacroStatement.Comment("Cannot replace unrecognized content")));
            Assert.Throws<NotSupportedException>(() => document.Tables["Contacts"].RemoveDataMacro(AccessDataMacroEvent.AfterInsert));
            Assert.Contains(document.Diagnostics, x => x.Code == "access.data-macro.opaque");
            Assert.Equal(macroPayload, document.Catalog["Contacts"].NativePayloads["LvExtra"].ToBytes());
            Assert.True(document.Tables["Contacts"].RowCount > 0);
            Assert.Equal("Synthetic form 1", document.Forms["BoundForm1"].Definition!.Caption);
            Assert.Contains("Zażółć", Assert.Single(document.VbaProject.Modules).Source);
            using MemoryStream output = new MemoryStream(); document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void EmptyDesktopFormResizesWithoutChangingOtherStreams(string fixture) {
            using var document = AccessDocument.Load(Fixture(fixture));
            var form = document.Forms["FixtureForm"];
            var original = form.Streams.ToDictionary(s => s.Path, s => s.Payload.ToBytes());
            Assert.Throws<KeyNotFoundException>(() => form.Sections[AccessSection.FormFooter].Height = Twips(600));
            Assert.Throws<ArgumentOutOfRangeException>(() => form.Width = Twips(31681));
            Assert.False(document.IsModified);
            form.Sections[AccessSection.Detail].Height = Twips(6100);
            Assert.Equal(6100, Assert.Single(form.Definition!.Children).HeightTwips);
            form.Width = Twips(4100);
            form.Sections[AccessSection.Detail].Height = Twips(500);
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var reloaded = AccessDocument.Load(output);
            var saved = reloaded.Forms["FixtureForm"];
            Assert.Equal(4100, saved.Definition!.WidthTwips);
            Assert.Equal(500, Assert.Single(saved.Definition.Children).HeightTwips);
            Assert.Equal("Synthetic OfficeIMO form", saved.Definition.Caption);
            Assert.Equal(original.Count, saved.Streams.Count);
            foreach (var stream in saved.Streams.Where(s => s.Path != saved.StoragePath + "Blob"))
                Assert.Equal(original[stream.Path], stream.Payload.ToBytes());
            saved.Sections[AccessSection.Detail].Height = Twips(5952);
            saved.Width = Twips(6994);
            foreach (var stream in saved.Streams)
                Assert.Equal(original[stream.Path], stream.Payload.ToBytes());
        }

        [Fact]
        public void ConflictingDeltaBlocksDesignerEditsAndKeepsTheOriginalFile() {
            byte[] bytes = File.ReadAllBytes(Fixture("Application/objects-jet4.mdb"));
            using var source = AccessDocument.Load(new MemoryStream(bytes));
            var delta = source.Forms["FixtureForm"].Streams.Single(s => s.Path.EndsWith("/BlobDelta", StringComparison.Ordinal));
            var strict = new AccessSaveOptions { RequireResolvedDesignerEvents = true };
            Assert.Equal(AccessOperationStatus.Supported, source.AssessSave(strict).Status);
            // The Jet file retains a previous copy of the same mini sector.
            // Change both copies and confirm which bytes the active stream exposes.
            var expected = delta.Payload.ToBytes();
            var prefix = expected.Take(32).ToArray();
            int first = bytes.AsSpan().IndexOf(prefix);
            int last = bytes.AsSpan().LastIndexOf(prefix);
            Assert.True(first >= 0 && last > first);
            BitConverter.GetBytes(221u).CopyTo(bytes, first + 10);
            BitConverter.GetBytes(221u).CopyTo(bytes, last + 10);
            BitConverter.GetBytes(221u).CopyTo(expected, 10);
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var form = document.Forms["FixtureForm"];
            Assert.Equal(expected, form.Streams.Single(s => s.Path == delta.Path).Payload.ToBytes());
            Assert.Null(form.Definition);
            Assert.Contains(document.AssessSave(strict).Diagnostics,
                d => d.Code == "access.events.unverified-designer" && d.Location == form.Id.ToString());
            Assert.Throws<NotSupportedException>(() => form.Caption = "Unresolved");
            Assert.Throws<NotSupportedException>(() => form.Width = Twips(4100));
            Assert.Throws<NotSupportedException>(() => form.Sections[AccessSection.Detail].Height = Twips(500));
            var report = document.AssessSave("copy.accdb", strict);
            Assert.Contains(report.Diagnostics, d => d.Code == "access.events.unverified-designer" && d.Location == form.Id.ToString());
            Assert.Contains(report.Diagnostics, d => d.Code == "access.conversion.blocked.opaque-designer" && d.Location == form.Id.ToString());
            Assert.Single(report.Diagnostics, d => d.Code == "access.conversion.blocked.section-auto-height" && d.Location == form.Id.ToString());
            Assert.DoesNotContain(report.Diagnostics, d => d.Code == "access.conversion.blocked.designer-delta" && d.Location == form.Id.ToString());
            Assert.False(document.IsModified);
            using var output = new MemoryStream();
            document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void StaticReportRejectsConflictingCachedLabelEdges(string fixture) {
            var bytes = File.ReadAllBytes(Fixture(fixture));
            // Property 284 is LayoutCachedWidth, the right edge at 100 + 4000 twips.
            var edge = new byte[] { 28, 1, 0, 0, 77, 2, 3, 0, 0, 0, 4, 0, 0, 0, 4, 0, 0, 0, 4, 16, 0, 0 };
            bytes[FindUniquePayload(bytes, edge) + 18]++;
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var report = document.Reports["FixtureReport"];
            var paper = report.ReadPageSettings();
            Assert.Throws<NotSupportedException>(() => report.CreateUnboundReportPage(paper));
            Assert.Throws<NotSupportedException>(() => report.Controls["Label0"].Bounds = Bounds(100, 100, 4000, 450));
            Assert.False(document.Capabilities.Single(c => c.Operation == "report.render").IsSupported);
            Assert.False(document.IsModified);
        }

        private static int FindUniquePayload(byte[] bytes, byte[] payload) {
            int match = -1;
            for (int offset = 0; offset <= bytes.Length - payload.Length; offset++) {
                int index = 0;
                while (index < payload.Length && bytes[offset + index] == payload[index]) index++;
                if (index != payload.Length) continue;
                Assert.Equal(-1, match); match = offset;
            }
            Assert.True(match >= 0); return match;
        }

        [Theory]
        [InlineData(0x100u)]
        [InlineData(uint.MaxValue)]
        public void UnknownDesignerPropertyRetainsItsFullNativeTypeAndPayload(uint nativeType) {
            byte[] bytes = File.ReadAllBytes(Fixture("Designer/designer-ace12.accdb"));
            byte[] caption = System.Text.Encoding.Unicode.GetBytes("Synthetic form 1");
            int match = FindUniquePayload(bytes, caption);
            // A designer property stores its four-byte type twelve bytes before its payload.
            int typeOffset = match - 12;
            for (int index = 0; index < 4; index++) bytes[typeOffset + index] = (byte)(nativeType >> (index * 8));
            using MemoryStream input = new MemoryStream(bytes);
            using AccessDocument document = AccessDocument.Load(input);
            AccessDesignerProperty property = Assert.Single(document.Forms["BoundForm1"].Definition!.Properties, x => x.NativeType == nativeType);
            Assert.Equal(nativeType, property.Payload.NativeType);
            AccessOpaqueValue value = Assert.IsType<AccessOpaqueValue>(property.Value);
            Assert.Equal(nativeType, value.NativeType); Assert.Equal(caption, value.ToBytes());
            Assert.Equal(caption, property.Payload.ToBytes());
            using MemoryStream output = new MemoryStream(); document.Save(output);
            Assert.Equal(bytes, output.ToArray());
        }
    }
}

using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessApplicationRemovalTests {
        private static byte[] Save(AccessDocument document) {
            using var stream = new MemoryStream();
            document.Save(stream);
            return stream.ToArray();
        }

        private static string[] Permissions(AccessDocument document, int id) {
            var result = new List<string>();
            using var rows = document.SystemTables["MSysACEs"].OpenDataReader();
            while (rows.Read()) {
                if (Convert.ToInt32(rows["ObjectId"]) != id) continue;
                result.Add($"{Convert.ToBase64String((byte[])rows["SID"])}:{rows["ACM"]}:{rows["FInheritable"]}");
            }
            return result.OrderBy(x => x, StringComparer.Ordinal).ToArray();
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void RemovingAMacroKeepsOtherSlotsAndRollsBackObjectIdentity(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Samples").Columns.Add("KeyId", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var first = app.Macros.Add("FirstOne", AccessMacroAction.Beep);
            var middle = app.Macros.Add("SecondOne", AccessMacroAction.StopMacro);
            var last = app.Macros.Add("ThirdOne", AccessMacroAction.MessageBox("Hello"));
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360));
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            form.BindProcedure(AccessEventKind.Open);
            form.BindMacro(AccessEventKind.Click, last, "Title");
            var before = Save(app);
            using var original = AccessDocument.Load(new MemoryStream(before));
            var removedId = middle.CatalogEntry.NativeId;
            Assert.NotEmpty(Permissions(original, removedId));
            Assert.Throws<InvalidOperationException>(() => app.Macros.Remove(last.Name));
            Assert.Throws<OperationCanceledException>(() => app.Macros.Remove(first.Name, new System.Threading.CancellationToken(true)));
            using (app.BeginUpdate()) {
                app.Macros.Remove("secondone");
                Assert.Throws<InvalidOperationException>(() => middle.SetActions(AccessMacroAction.Beep));
                app.Macros.Add("SecondOne", AccessMacroAction.Beep);
            }
            Assert.Same(middle, app.Macros["SecondOne"]);
            Assert.Equal(before, Save(app));
            middle.SetActions(AccessMacroAction.Beep);
            app.Macros.Remove(middle.Name);
            using var saved = AccessDocument.Load(new MemoryStream(Save(app)));
            Assert.Equal(new[] { "FirstOne", "ThirdOne" }, saved.Macros.Select(m => m.Name));
            Assert.DoesNotContain(saved.Catalog, entry => entry.NativeId == removedId);
            Assert.Empty(Permissions(saved, removedId));
            Assert.DoesNotContain(saved.ApplicationStreams, s => s.Path.StartsWith(middle.StoragePath!, StringComparison.Ordinal));
            Assert.Equal(last.StoragePath, saved.Macros[last.Name].StoragePath);
            Assert.Equal(Permissions(original, last.CatalogEntry.NativeId), Permissions(saved, last.CatalogEntry.NativeId));
            Assert.Equal(saved.Macros[last.Name].Id, Assert.Single(saved.Dependencies, d => d.Kind == "event-macro").TargetObjectId);
            Assert.Equal(original.GetVbaProject().GetModule("Form_Inventory").Source, saved.GetVbaProject().GetModule("Form_Inventory").Source);

            saved.Macros.Remove(first.Name);
            saved.Forms["Inventory"].SetEventBinding(AccessEventKind.Click, null, "Title");
            saved.Macros.Remove(last.Name);
            using var empty = AccessDocument.Load(new MemoryStream(Save(saved)));
            Assert.Empty(empty.Macros);
            Assert.DoesNotContain(empty.Dependencies, d => d.Kind == "event-macro");
            empty.Macros.Add("Review", AccessMacroAction.Beep);
            using var recreated = AccessDocument.Load(new MemoryStream(Save(empty)));
            Assert.Equal("Scripts/0/", Assert.Single(recreated.Macros).StoragePath);
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, true)]
        [InlineData(AccessFileFormat.Mdb, false)]
        [InlineData(AccessFileFormat.Accdb, true)]
        [InlineData(AccessFileFormat.Accdb, false)]
        public void RemovingADesignerKeepsItsNamesakeAndReleasesOnlyItsOwnReferences(AccessFileFormat format, bool report) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Samples").Columns.Add("KeyId", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var field = app.Tables["Samples"].Columns["KeyId"];
            AccessDesign Layout() => new AccessDesign("Items", 5000, 800).TextBox("NumberBox", field, 100, 100, 1200, 360);
            var collection = report ? app.Reports : app.Forms;
            var target = collection.Add("Details", Layout());
            var sibling = (report ? app.Forms : app.Reports).Add("Details", Layout());
            string receiver = report ? "Form" : "Report";
            sibling.CodeBehind($"Private Sub {receiver}_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            sibling.BindProcedure(AccessEventKind.Open);
            var macro = app.Macros.Add("Review", AccessMacroAction.Beep);
            target.BindMacro(AccessEventKind.Open, macro);
            Assert.True(app.Capabilities.Single(c => c.Operation == "application.designer.remove").IsSupported);
            Assert.False(app.Capabilities.Single(c => c.Operation == "application.macro.remove").IsSupported);
            int id = target.CatalogEntry.NativeId;
            var before = Save(app);
            using var original = AccessDocument.Load(new MemoryStream(before));
            Assert.NotEmpty(Permissions(original, id));
            Assert.Throws<NotSupportedException>(() => (report ? app.Forms : app.Reports).Remove("Details"));
            using (app.BeginUpdate()) {
                collection.Remove("Details");
                Assert.Throws<InvalidOperationException>(() => target.SetCaption("Detached"));
                Assert.DoesNotContain(app.Dependencies, d => d.SourceObjectId == target.Id);
                app.Macros.Remove("Review");
            }
            Assert.Equal(before, Save(app));
            Assert.Same(target, collection["Details"]);
            Assert.Same(macro, app.Macros["Review"]);
            Assert.Throws<InvalidOperationException>(() => app.Macros.Remove("Review"));

            collection.Remove("Details");
            Assert.Same(sibling, (report ? app.Forms : app.Reports)["Details"]);
            using var saved = AccessDocument.Load(new MemoryStream(Save(app)));
            Assert.Empty(report ? saved.Reports : saved.Forms);
            Assert.False(saved.Capabilities.Single(c => c.Operation == "application.designer.remove").IsSupported);
            Assert.True(saved.Capabilities.Single(c => c.Operation == "application.macro.remove").IsSupported);
            Assert.Empty(Permissions(saved, id));
            Assert.DoesNotContain(saved.ApplicationStreams, s => s.Path.StartsWith(target.StoragePath!, StringComparison.Ordinal));
            Assert.DoesNotContain(saved.Dependencies, d => d.Kind == "event-macro");
            Assert.Equal("Review", Assert.Single(saved.Macros).Name);
            Assert.Equal("Samples", Assert.Single(saved.Tables).Name);
            var retained = Assert.Single(report ? saved.Forms : saved.Reports);
            Assert.Equal(sibling.CatalogEntry.NativeId, retained.CatalogEntry.NativeId);
            Assert.Equal(Permissions(original, sibling.CatalogEntry.NativeId), Permissions(saved, retained.CatalogEntry.NativeId));
            Assert.Contains(AccessAudit.Inspect(saved).References, r => r.SourceName == "Details" && r.Kind == "event-binding" &&
                r.Status == "resolved" && r.TargetName == receiver + "_Details");
            var replacement = collection.Add("Details", Layout());
            Assert.NotEqual(target.Id, replacement.Id);
            Assert.Equal(target.StoragePath, replacement.StoragePath);
            Assert.Throws<InvalidOperationException>(() => target.SetCaption("Stale"));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ExplicitClassRemovalKeepsSurvivingHandlersAndSupportsAnEmptyProject(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Samples").Columns.Add("KeyId", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            AccessDesign Layout() => new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360);
            var form = app.Forms.Add("Inventory", Layout());
            var report = app.Reports.Add("Inventory", Layout());
            Assert.Throws<NotSupportedException>(() => app.Forms.RemoveWithCodeBehind("Inventory"));
            form.CodeBehind("Private Sub Title_Click()\r\nEnd Sub\r\n");
            form.BindProcedure(AccessEventKind.Click, "Title");
            report.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\n    Cancel = True\r\nEnd Sub\r\n");
            report.BindProcedure(AccessEventKind.Open);
            var before = Save(app);
            var stale = app.GetVbaProject();
            var retained = stale.GetModule("Report_Inventory").Source;
            Assert.Throws<NotSupportedException>(() => app.Forms.Remove("Inventory"));
            Assert.Throws<InvalidDataException>(() => app.Forms.RemoveWithCodeBehind("Inventory",
                new OfficeVbaWriteOptions { MaximumProjectBytes = 1 }));
            using (app.BeginUpdate()) {
                app.Forms.RemoveWithCodeBehind("Inventory");
                Assert.Empty(app.Forms);
                Assert.Equal("Report_Inventory", Assert.Single(app.VbaProject.ModuleNames));
                app.Reports.RemoveWithCodeBehind("Inventory");
                Assert.Empty(app.GetVbaProject().Modules);
            }
            Assert.Same(form, app.Forms["Inventory"]);
            Assert.Same(report, app.Reports["Inventory"]);
            Assert.Equal(before, Save(app));

            app.Forms.RemoveWithCodeBehind("Inventory");
            Assert.Throws<NotSupportedException>(() => app.SetVbaProject(stale));
            using var one = AccessDocument.Load(new MemoryStream(Save(app)));
            Assert.Empty(one.Forms);
            Assert.Equal(retained, Assert.Single(one.GetVbaProject().Modules).Source);
            Assert.Contains(AccessAudit.Inspect(one).References, r => r.Kind == "event-binding" &&
                r.Status == "resolved" && r.TargetName == "Report_Inventory");
            one.Reports.RemoveWithCodeBehind("Inventory");
            using var empty = AccessDocument.Load(new MemoryStream(Save(one)));
            Assert.Empty(empty.GetVbaProject().Modules);
            Assert.Empty(empty.Reports);
            var replacement = empty.Forms.Add("Inventory", Layout());
            replacement.EditLayout(d => d.Label("Note", "Status", 1500, 100, 1400, 360));
            replacement.CodeBehind("Private Sub Form_Load()\r\nEnd Sub\r\n");
            replacement.BindProcedure(AccessEventKind.Load);
            using var recreated = AccessDocument.Load(new MemoryStream(Save(empty)));
            var current = Assert.Single(recreated.GetVbaProject().Modules);
            Assert.Equal("Form_Inventory", current.Name);
            Assert.Contains("Form_Load()", current.Source);
            Assert.DoesNotContain("Title_Click()", current.Source);
        }

        [Fact]
        public void UnknownReferencesBlockRemovalAndPreserveTheOriginalMacro() {
            using var schema = AccessDocument.Create();
            schema.Tables.Add("Samples").Columns.Add("KeyId", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var macro = app.Macros.Add("Review", AccessMacroAction.Beep);
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360));
            form.SetEventBinding(AccessEventKind.Open, "=Len(\"sample\")");
            var before = Save(app);
            Assert.Throws<NotSupportedException>(() => app.Macros.Remove(macro.Name));
            Assert.Equal(before, Save(app));
            form.SetEventBinding(AccessEventKind.Open, null);
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\n    Dim localValue As Long\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            before = Save(app);
            Assert.Throws<NotSupportedException>(() => app.Forms.RemoveWithCodeBehind("Inventory"));
            Assert.Throws<NotSupportedException>(() => app.Macros.Remove(macro.Name));
            Assert.Equal(before, Save(app));
        }
    }
}

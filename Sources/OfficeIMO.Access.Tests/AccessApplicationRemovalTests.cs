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
            var first = schema.Macros.Add("FirstOne", AccessMacroAction.Beep);
            var middle = schema.Macros.Add("SecondOne", AccessMacroAction.StopMacro);
            var last = schema.Macros.Add("ThirdOne", AccessMacroAction.MessageBox("Hello"));
            var form = schema.Forms.Add("Inventory", new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360));
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            form.BindProcedure(AccessEventKind.Open);
            form.BindMacro(AccessEventKind.Click, last, "Title");
            var before = Save(schema);
            using var original = AccessDocument.Load(new MemoryStream(before));
            var removedId = middle.CatalogEntry.NativeId;
            Assert.NotEmpty(Permissions(original, removedId));
            Assert.Throws<InvalidOperationException>(() => schema.Macros.Remove(last.Name));
            Assert.Throws<OperationCanceledException>(() => schema.Macros.Remove(first.Name, new System.Threading.CancellationToken(true)));
            using (schema.BeginUpdate()) {
                schema.Macros.Remove("secondone");
                Assert.Throws<InvalidOperationException>(() => middle.Actions(AccessMacroAction.Beep));
                schema.Macros.Add("SecondOne", AccessMacroAction.Beep);
            }
            Assert.Same(middle, schema.Macros["SecondOne"]);
            Assert.Equal(before, Save(schema));
            middle.Actions(AccessMacroAction.Beep);
            schema.Macros.Remove(middle.Name);
            using var saved = AccessDocument.Load(new MemoryStream(Save(schema)));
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
            var field = schema.Tables["Samples"].Columns["KeyId"];
            AccessDesign Layout() => new AccessDesign("Items", 5000, 800).TextBox("NumberBox", field, 100, 100, 1200, 360);
            var collection = report ? schema.Reports : schema.Forms;
            var target = collection.Add("Details", Layout());
            var sibling = (report ? schema.Forms : schema.Reports).Add("Details", Layout());
            string receiver = report ? "Form" : "Report";
            sibling.CodeBehind($"Private Sub {receiver}_Open(Cancel As Integer)\r\nEnd Sub\r\n");
            sibling.BindProcedure(AccessEventKind.Open);
            var macro = schema.Macros.Add("Review", AccessMacroAction.Beep);
            target.BindMacro(AccessEventKind.Open, macro);
            Assert.True(schema.Capabilities.Single(c => c.Operation == "application.designer.remove").IsSupported);
            Assert.False(schema.Capabilities.Single(c => c.Operation == "application.macro.remove").IsSupported);
            int id = target.CatalogEntry.NativeId;
            var before = Save(schema);
            using var original = AccessDocument.Load(new MemoryStream(before));
            Assert.NotEmpty(Permissions(original, id));
            Assert.Throws<NotSupportedException>(() => (report ? schema.Forms : schema.Reports).Remove("Details"));
            using (schema.BeginUpdate()) {
                collection.Remove("Details");
                Assert.Throws<InvalidOperationException>(() => target.Caption = "Detached");
                Assert.DoesNotContain(schema.Dependencies, d => d.SourceObjectId == target.Id);
                schema.Macros.Remove("Review");
            }
            Assert.Equal(before, Save(schema));
            Assert.Same(target, collection["Details"]);
            Assert.Same(macro, schema.Macros["Review"]);
            Assert.Throws<InvalidOperationException>(() => schema.Macros.Remove("Review"));

            collection.Remove("Details");
            Assert.Same(sibling, (report ? schema.Forms : schema.Reports)["Details"]);
            using var saved = AccessDocument.Load(new MemoryStream(Save(schema)));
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
            Assert.Contains(saved.Audit().References, r => r.SourceName == "Details" && r.Kind == "event-binding" &&
                r.Status == "resolved" && r.TargetName == receiver + "_Details");
            var replacement = collection.Add("Details", Layout());
            Assert.NotEqual(target.Id, replacement.Id);
            Assert.Equal(target.StoragePath, replacement.StoragePath);
            Assert.Throws<InvalidOperationException>(() => target.Caption = "Stale");
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ExplicitClassRemovalKeepsSurvivingHandlersAndSupportsAnEmptyProject(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Samples").Columns.Add("KeyId", AccessDataType.Int32);
            AccessDesign Layout() => new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360);
            var form = schema.Forms.Add("Inventory", Layout());
            var report = schema.Reports.Add("Inventory", Layout());
            form.CodeBehind("Private Sub Title_Click()\r\nEnd Sub\r\n");
            form.BindProcedure(AccessEventKind.Click, "Title");
            report.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\n    Cancel = True\r\nEnd Sub\r\n");
            report.BindProcedure(AccessEventKind.Open);
            var before = Save(schema);
            var stale = schema.GetVbaProject();
            var retained = stale.GetModule("Report_Inventory").Source;
            Assert.Throws<NotSupportedException>(() => schema.Forms.Remove("Inventory"));
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => schema.Forms.Remove("Inventory", true, new OfficeVbaEditOptions { MaxProjectBytes = 1 }));
            using (schema.BeginUpdate()) {
                schema.Forms.Remove("Inventory", true);
                Assert.Empty(schema.Forms);
                Assert.Equal("Report_Inventory", Assert.Single(schema.VbaProject.ModuleNames));
                schema.Reports.Remove("Inventory", true);
                Assert.Empty(schema.GetVbaProject().Modules);
            }
            Assert.Same(form, schema.Forms["Inventory"]);
            Assert.Same(report, schema.Reports["Inventory"]);
            Assert.Equal(before, Save(schema));

            schema.Forms.Remove("Inventory", true);
            Assert.Throws<NotSupportedException>(() => schema.SetVbaProject(stale));
            using var one = AccessDocument.Load(new MemoryStream(Save(schema)));
            Assert.Empty(one.Forms);
            Assert.Equal(retained, Assert.Single(one.GetVbaProject().Modules).Source);
            Assert.Contains(one.Audit().References, r => r.Kind == "event-binding" &&
                r.Status == "resolved" && r.TargetName == "Report_Inventory");
            one.Reports.Remove("Inventory", true);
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
            var macro = schema.Macros.Add("Review", AccessMacroAction.Beep);
            var form = schema.Forms.Add("Inventory", new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360));
            form.SetEventBinding(AccessEventKind.Open, "=Len(\"sample\")");
            var before = Save(schema);
            Assert.Throws<NotSupportedException>(() => schema.Macros.Remove(macro.Name));
            Assert.Equal(before, Save(schema));
            form.SetEventBinding(AccessEventKind.Open, null);
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\n    Dim localValue As Long\r\nEnd Sub\r\n");
            form.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
            before = Save(schema);
            Assert.Throws<NotSupportedException>(() => schema.Forms.Remove("Inventory", true));
            Assert.Throws<NotSupportedException>(() => schema.Macros.Remove(macro.Name));
            Assert.Equal(before, Save(schema));
        }
    }
}

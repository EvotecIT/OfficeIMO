using System.Text;
using OfficeIMO.Access;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessAuditTests {
        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void StagedEventsCanBeRepairedOrRolledBackBeforeCommit(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            using var app = model.BuildApplication();
            var form = app.Forms.Add("Editor", new AccessDesign("Items").Label("Title", "Items", 0, 0, 1200, 360));
            var report = app.Reports.Add("Listing", new AccessDesign("List").Label("Heading", "List", 0, 0, 1200, 360));
            var macro = app.Macros.Add("Review", AccessMacroAction.StopMacro);
            form.BindMacro(AccessEventKind.Click, macro, "Title");
            const string handler = "Private Sub Report_Open(Cancel As Integer)\r\nEnd Sub\r\n";
            report.CodeBehind(handler);
            report.BindProcedure(AccessEventKind.Open);
            long revision = app.Revision;
            using (app.BeginUpdate()) {
                form.SetEventBinding(AccessEventKind.Click, "Missing", "Title");
                report.CodeBehind("Private Sub Report_Open(Cancel As Long)\r\nEnd Sub\r\n");
                var issues = app.ValidateDesignerEvents();
                Assert.Equal(2, issues.Count);
                Assert.Contains(issues, d => d.ObjectId == form.Id);
                Assert.Contains(issues, d => d.ObjectId == report.Id);
                Assert.All(issues, d => Assert.Equal("access.events.unresolved", d.Code));
                Assert.Throws<OperationCanceledException>(() => app.ValidateDesignerEvents(new CancellationToken(true)));
            }
            Assert.Equal(revision, app.Revision);
            Assert.Empty(app.ValidateDesignerEvents());
            using (var edit = app.BeginUpdate()) {
                report.CodeBehind("Option Explicit\r\n");
                Assert.Equal(report.Id, Assert.Single(app.ValidateDesignerEvents()).ObjectId);
                report.CodeBehind("Option Explicit\r\n" + handler);
                long repaired = app.Revision;
                Assert.Empty(app.ValidateDesignerEvents());
                Assert.Equal(repaired, app.Revision);
                edit.Commit();
            }
            using var output = new MemoryStream();
            app.Save(output, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
            output.Position = 0;
            using var saved = AccessDocument.Load(output, new AccessLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
            Assert.Empty(saved.ValidateDesignerEvents());
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void ComparisonLocatesBrokenProcedureBindingsWithoutExposingSource(AccessFileFormat format) {
            using var schema = AccessDocument.Create(new AccessCreateOptions { Format = format });
            schema.Tables.Add("Samples").Columns.Add("KeyId", AccessDataType.Int32);
            using var app = schema.BuildApplication();
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 5000, 800).Label("Title", "Items", 100, 100, 1200, 360));
            var report = app.Reports.Add("Listing", new AccessDesign("List", 5000, 800).Label("Heading", "List", 100, 100, 1200, 360));
            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\nEnd Sub\r\nPrivate Sub Title_Click()\r\nEnd Sub\r\n");
            form.BindProcedure(AccessEventKind.Open);
            form.BindProcedure(AccessEventKind.Click, "Title");
            report.CodeBehind("Private Sub Report_Open(ByRef Cancel As Integer)\r\nEnd Sub\r\n");
            report.BindProcedure(AccessEventKind.Open);
            AccessDocument Reopen() {
                using var buffer = new MemoryStream();
                app.Save(buffer);
                buffer.Position = 0;
                return AccessDocument.Load(buffer);
            }
            var strict = new AccessSaveOptions { RequireResolvedDesignerEvents = true };
            Assert.Equal(AccessOperationStatus.Supported, app.AssessSave(strict).Status);
            using var before = Reopen();
            var original = AccessAudit.Inspect(before);
            Assert.Equal(2, original.References.Count(r => r.Kind == "event-binding" && r.Status == "resolved" &&
                r.TargetKind == "vba-module" && r.TargetName == "Form_Inventory"));
            form.CodeBehind("Private Sub Form_Open(Cancel As Long)\r\n    ' Internal note\r\nEnd Sub\r\n");
            using var destination = new MemoryStream(new byte[] { 1, 2, 3 });
            var failure = Assert.Throws<AccessOperationNotSupportedException>(() => app.Save(destination, strict));
            var issue = Assert.Single(failure.Report.Diagnostics);
            Assert.Equal("access.events.unresolved", issue.Code);
            Assert.Equal(form.Id, issue.ObjectId);
            Assert.Equal(new byte[] { 1, 2, 3 }, destination.ToArray());
            using var after = Reopen();
            Assert.Equal(AccessOperationStatus.Unsupported, after.AssessSave(strict).Status);
            var current = AccessAudit.Inspect(after);
            Assert.False(after.IsModified);
            Assert.Empty(after.ChangeJournal);
            var props = Assert.Single(current.Objects, o => o.Kind == "form" && o.Name == "Inventory").Properties;
            Assert.Contains(props, p => p.Name == "designer.events.Open.procedureStatus" && p.Value == "signature-mismatch");
            Assert.Contains(props, p => p.Name.EndsWith(".events.Click.procedureStatus", StringComparison.Ordinal) && p.Value == "missing");
            Assert.DoesNotContain(current.Objects.SelectMany(o => o.Properties), p =>
                p.Value?.Contains("Cancel As Long") == true || p.Value?.Contains("Internal note") == true);
            var changes = AccessAudit.Compare(before, after);
            Assert.Equal(2, changes.RemovedReferences.Count(r => r.Kind == "event-binding" && r.TargetName == "Form_Inventory"));
            Assert.Equal(2, changes.AddedReferences.Count(r => r.Kind == "event-binding" && r.Status == "unresolved" && r.TargetName == null));

            form.CodeBehind("Private Sub Form_Open(Cancel As Integer)\r\n    Dim localValue As Long\r\nEnd Sub\r\n");
            Assert.Equal(AccessOperationStatus.Unsupported, app.AssessSave(strict).Status);
            var limited = AccessAudit.Inspect(app);
            Assert.Equal(2, limited.Objects.Single(o => o.Name == "Inventory" && o.Kind == "form").Properties.Count(p => p.Value == "unverified"));
            Assert.Contains(limited.References, r => r.Kind == "event-binding" && r.Status == "resolved" && r.TargetName == "Report_Listing");

            form.CodeBehind("Option Explicit\r\n");
            var noHandlers = AccessAudit.Inspect(app).Objects.Single(o => o.Name == "Inventory" && o.Kind == "form");
            Assert.Equal(2, noHandlers.Properties.Count(p => p.Name.EndsWith(".procedureStatus", StringComparison.Ordinal) && p.Value == "missing"));
        }

        [Fact]
        public void ResourceComparisonDetectsAnOpaqueAttachmentChangeWithoutExposingPaths() {
            string path = Fixture("Designer", "designer-ace12.accdb");
            using var original = AccessDocument.Load(path);
            var theme = Assert.Single(original.Resources);
            var attachment = Assert.Single(theme.Data!.EnumerateAttachments());
            var encoded = attachment.GetEncodedBytes();
            var resource = Assert.Single(AccessAudit.Inspect(original).Objects, item => item.Kind == "resource");
            Assert.Equal("1", resource.Name);
            Assert.Contains(resource.Properties, p => p.Name == "attachmentCount" && p.Value == "1");
            Assert.Contains(resource.Properties, p => p.Name == "attachments[0].encodedSha256" &&
                p.Value == "41d4d2b2b33a048d3c6abb5e657bf7d1c5052cc70fc53faf362f75f16db13b6d");
            Assert.DoesNotContain(resource.Properties, p => p.Value?.Contains(theme.Name!) == true ||
                p.Value?.Contains(attachment.FileName!) == true);

            // Corrupt the compressed stream in a private copy. Auditing must never inflate it.
            var bytes = File.ReadAllBytes(path);
            int offset = bytes.AsSpan().IndexOf(encoded.AsSpan(0, 64));
            Assert.True(offset >= 0);
            bytes[offset + 8] ^= 0xff;
            using var input = new MemoryStream(bytes);
            using var modified = AccessDocument.Load(input);
            var change = Assert.Single(AccessAudit.Compare(original, modified).ObjectChanges);
            Assert.Equal("resource", change.Kind);
            Assert.Equal(resource.Name, change.Name);
            Assert.Equal("attachments[0].encodedSha256", Assert.Single(change.Properties));
        }

        [Fact]
        public void MixedMacroEditsPreserveThemeAndVbaAndIdentifyNestedFieldReads() {
            string path = Fixture("Designer", "designer-ace12.accdb");
            using var before = AccessDocument.Load(path);
            using var app = AccessDocument.Load(path);
            byte[] Theme(AccessDocument document) =>
                Assert.Single(Assert.Single(document.Resources).Data!.EnumerateAttachments()).GetEncodedBytes();
            var originalTheme = Theme(before);
            var form = app.Forms["BoundForm1"];
            const string privateText = "Unpublished customer note";
            using (var update = app.BeginUpdate()) {
                form.SetClickMacro("Title1", AccessMacroAction.MessageBox(privateText), AccessMacroAction.StopMacro);
                app.Macros["StopHere"].SetActions(AccessMacroAction.Beep, AccessMacroAction.StopMacro);
                app.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
                    AccessDataMacroStatement.IfFields("Id", AccessComparison.Equal, "GroupId",
                        AccessDataMacroStatement.SetLocalVariableFromField("Customer", "DisplayName"))
                    .Else(AccessDataMacroStatement.IfNull("GroupId", AccessDataMacroStatement.RaiseError(5101, privateText))));
                update.Commit();
            }

            using var stream = new MemoryStream();
            app.Save(stream);
            stream.Position = 0;
            using var after = AccessDocument.Load(stream);
            Assert.Equal(originalTheme, Theme(after));
            Assert.Equal(Assert.Single(before.VbaProject.Modules).Source, Assert.Single(after.VbaProject.Modules).Source);
            var audit = AccessAudit.Inspect(after);
            var click = Assert.Single(audit.References, r => r.SourceName == "BoundForm1" && r.Kind == "event-binding");
            Assert.Equal("resolved", click.Status);
            Assert.Equal("embedded-macro", click.TargetKind);
            Assert.Equal(click.SourceMember + ".embeddedMacro", click.TargetName);
            var designer = Assert.Single(audit.Objects, o => o.Kind == "form" && o.Name == "BoundForm1");
            var macro = Assert.Single(audit.Objects, o => o.Kind == "macro" && o.Name == "StopHere");
            Assert.Contains(macro.Properties, p => p.Name == "actions[0].name" && p.Value == "Beep");
            Assert.Contains(designer.Properties, p => p.Name == click.TargetName + ".actions[0].name" && p.Value == "MsgBox");
            var fields = audit.References.Where(r => r.Kind == "macro-field").ToDictionary(r => r.SourceMember!, r => r);
            Assert.Equal(4, fields.Count);
            Assert.All(fields.Values, r => {
                Assert.Equal("Contacts.BeforeChange", r.SourceName);
                Assert.Equal("resolved", r.Status);
                Assert.Equal("Contacts", r.TargetTable);
            });
            Assert.Equal("Id", fields["body[0].field"].TargetName);
            Assert.Equal("GroupId", fields["body[0].otherField"].TargetName);
            Assert.Equal("DisplayName", fields["body[0].then[0].value"].TargetName);
            Assert.Equal("GroupId", fields["body[0].else[0].field"].TargetName);
            Assert.DoesNotContain(audit.Objects.SelectMany(o => o.Properties), p => p.Value?.Contains(privateText) == true);
            var changes = AccessAudit.Compare(before, after);
            var edited = Assert.Single(changes.ObjectChanges, c => c.Kind == "form" && c.Name == "BoundForm1");
            Assert.Contains(click.TargetName + ".payloads[0].sha256", edited.Properties);
            Assert.Equal(4, changes.AddedReferences.Count(r => r.Kind == "macro-field"));
            Assert.DoesNotContain(changes.ObjectChanges, c => c.Kind is "vba-module" or "resource" || c.Name == "AutoExec");
        }

        [Fact]
        public void InspectionUsesStableObjectNamesAndLeavesDynamicReferencesUnresolved() {
            string path = Fixture("Application", "objects-ace12.accdb");
            using var before = AccessDocument.Load(path);
            using var after = AccessDocument.Load(path);
            AccessAuditSnapshot audit = AccessAudit.Inspect(before);

            Assert.Equal("Ace12", audit.Profile);
            Assert.Contains(audit.Objects, item => item.Kind == "form" && item.Name == "FixtureForm");
            AccessAuditObject module = Assert.Single(audit.Objects, item => item.Kind == "vba-module" && item.Name == "FixtureModule");
            Assert.Contains(module.Properties, property => property.Name == "sourceSha256" && property.Value?.Length == 64);
            Assert.DoesNotContain(module.Properties, property => property.Name is "source" or "path");
            Assert.Contains(audit.References, item => item.SourceName == "FixtureModule" && item.Status == "unresolved" && item.TargetName == null);

            AccessAuditComparison compared = AccessAudit.Compare(before, after);
            Assert.Empty(compared.ObjectChanges);
            Assert.Empty(compared.AddedReferences);
            Assert.Empty(compared.RemovedReferences);

            using var limited = AccessDocument.Load(path, new AccessLoadOptions { DecodeApplicationObjects = false });
            Assert.Throws<NotSupportedException>(() => AccessAudit.Compare(before, limited));
        }

        [Fact]
        public void InspectionMarksFilteredTablesAndComparisonRetainsSharedCoverageLimits() {
            string path = Fixture("Jet3", "testV1997.mdb");
            using var full = AccessDocument.Load(path);
            using var selected = AccessDocument.Load(path, new AccessLoadOptions { TableNames = new[] { full.Tables.First().Name } });

            Assert.False(AccessAudit.Inspect(full).IsTableSelection);
            Assert.True(AccessAudit.Inspect(selected).IsTableSelection);
            Assert.Throws<NotSupportedException>(() => AccessAudit.Compare(full, selected));

            AccessAuditComparison report = AccessAudit.Compare(full, full);
            Assert.Equal("NotDecoded", report.BeforeCoverage.VbaStatus);
            Assert.Equal("NotDecoded", report.AfterCoverage.VbaStatus);
            Assert.Empty(report.ObjectChanges);
        }

        [Fact]
        public void LinkedTableComparisonDetectsConnectionOptionChangesWithoutTrackingPasswords() {
            using var before = LinkedTableWithConnection(";PWD=one;Mode=0");
            using var rotatedPassword = LinkedTableWithConnection(";PWD=two;Mode=0");
            using var changedOption = LinkedTableWithConnection(";PWD=one;Mode=1");

            AccessAuditObjectChange change = Assert.Single(AccessAudit.Compare(before, changedOption).ObjectChanges);
            Assert.Equal("table", change.Kind);
            Assert.Equal("CredentialLink", change.Name);
            Assert.Equal("modified", change.Change);
            Assert.Equal(new[] { "connectionSha256" }, change.Properties);
            Assert.Empty(AccessAudit.Compare(before, rotatedPassword).ObjectChanges);

            AccessAuditObject link = Assert.Single(AccessAudit.Inspect(before).Objects,
                item => item.Kind == "table" && item.Name == "CredentialLink");
            AccessAuditProperty fingerprint = Assert.Single(link.Properties, property => property.Name == "connectionSha256");
            Assert.Matches("^[0-9a-f]{64}$", fingerprint.Value!);
            Assert.DoesNotContain(link.Properties, property => property.Value?.IndexOf("mode=0", StringComparison.OrdinalIgnoreCase) >= 0 ||
                property.Value?.IndexOf("pwd=", StringComparison.OrdinalIgnoreCase) >= 0 || property.Value?.Contains("[redacted]") == true);
        }

        [Fact]
        public void SelectedRowsAreMatchedByKeyAndDistinguishNullFromEmptyText() {
            using var before = Rows((1, null), (2, "removed"), (4, "unchanged"));
            using var after = Rows((4, "unchanged"), (1, ""), (3, "added"));

            AccessAuditComparison audit = AccessAudit.Compare(before, after, "Items", maxRows: 3);

            Assert.Empty(audit.ObjectChanges);
            Assert.Collection(audit.RowChanges,
                change => Assert.Equal(new AccessAuditRowChange("1", "modified"), change),
                change => Assert.Equal(new AccessAuditRowChange("2", "removed"), change),
                change => Assert.Equal(new AccessAuditRowChange("3", "added"), change));
            Assert.Throws<InvalidDataException>(() => AccessAudit.Compare(before, after, "Items", maxRows: 2));
        }

        [Fact]
        public void AttachmentExportWritesIndependentBytesAndLeavesNoDirectoryAfterLimitFailure() {
            string parent = Path.Combine(Path.GetTempPath(), "OfficeIMO-AccessAudit-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(parent);
            try {
                using var document = AccessDocument.Load(Fixture("Readers", "values-ace.accdb"));
                string output = Path.Combine(parent, "export");
                Assert.Throws<InvalidDataException>(() => AccessExtraction.ExportAttachments(document, "Structured", "Files",
                    output, maxAttachmentBytes: 255));
                Assert.Empty(Directory.GetFileSystemEntries(parent));

                AccessAttachmentExportReport report = AccessExtraction.ExportAttachments(document, "Structured", "Files", output + Path.DirectorySeparatorChar);
                AccessAttachmentExportFile attachment = Assert.Single(report.Files);
                Assert.Equal(1, attachment.RowNumber);
                Assert.Equal("attachment-00000001.bin", attachment.FileName);
                Assert.Equal("synthetic.bin", attachment.OriginalName);
                Assert.Equal(256, report.TotalBytes);
                Assert.Equal(Enumerable.Range(0, 256).Select(value => (byte)value).ToArray(),
                    File.ReadAllBytes(Path.Combine(output, attachment.FileName)));

                Assert.Throws<IOException>(() => AccessExtraction.ExportAttachments(document, "Structured", "Files", output));
                Assert.Single(Directory.GetFiles(output));
            } finally {
                Directory.Delete(parent, recursive: true);
            }
        }

        private static string Fixture(string directory, string file) =>
            Path.Combine(AppContext.BaseDirectory, "Fixtures", directory, file);

        private static AccessDocument LinkedTableWithConnection(string connection) {
            byte[] bytes = File.ReadAllBytes(Fixture("Generations", "access2002-2003.mdb"));
            // The DAO fixture's compressed native Unicode payload stores these ASCII bytes directly.
            byte[] stored = Encoding.ASCII.GetBytes(";PWD=Fixture123");
            byte[] replacement = Encoding.ASCII.GetBytes(connection);
            Assert.Equal(stored.Length, replacement.Length);
            int offset = Enumerable.Range(0, bytes.Length - stored.Length + 1).Single(index =>
                bytes[index] == stored[0] && stored.SequenceEqual(new ArraySegment<byte>(bytes, index, stored.Length)));
            Buffer.BlockCopy(replacement, 0, bytes, offset, replacement.Length);
            using var input = new MemoryStream(bytes, writable: false);
            return AccessDocument.Load(input);
        }

        private static AccessDocument Rows(params (int Key, string? Text)[] values) {
            using var modeled = AccessDocument.Create(new AccessCreateOptions {
                Format = AccessFileFormat.Accdb,
                CreatedAt = new DateTime(2026, 12, 1)
            });
            AccessTable table = modeled.Tables.Add("Items");
            table.Columns.Add("Id", AccessDataType.Int32);
            table.Columns.Add("Label", AccessDataType.ShortText, 40);
            table.Indexes.AddPrimaryKey("PK_Items", "Id");
            foreach (var (key, text) in values) {
                table.AppendRow(new AccessRowValues { ["Id"] = key, ["Label"] = text });
            }
            using var file = new MemoryStream();
            modeled.Save(file);
            return AccessDocument.Load(file);
        }
    }
}

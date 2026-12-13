using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text.Json;
using Com = System.Runtime.InteropServices.ComTypes;

namespace OfficeIMO.Access.Verification;

// Read the installed type library without registering it or starting Access.
// Only the known parameter declarations are copied into empty synthetic handlers.
[SupportedOSPlatform("windows")]
internal static class EventMetadataProbe {
    private const string Procedure = "[Event Procedure]";
    private sealed record Target(string Receiver, string Interface, string Events);
    private sealed record Binding(string Receiver, AccessEventKind Kind, string Declaration);

    internal static void Verify(string library, string output) {
        if (Directory.Exists(output)) throw new IOException("Use a fresh event verification directory.");
        var metadata = Read(Path.GetFullPath(library));
        Directory.CreateDirectory(output);
        var results = new List<object>();
        foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
            bool expanded = format == AccessFileFormat.Accdb;
            string file = Path.Combine(output, expanded ? "events.accdb" : "events.mdb");
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var fields = model.Tables.Add("Items").Columns;
            fields.Add("Item", AccessDataType.ShortText, 40);
            fields.Add("Active", AccessDataType.Boolean);
            fields.Add("Batch", AccessDataType.Int32);
            fields.Add("Units", AccessDataType.Int32);
            var archive = model.Tables.Add("Archive").Columns;
            archive.Add("Enabled", AccessDataType.Boolean);
            archive.Add("ProductName", AccessDataType.ShortText, 40);
            archive.Add("BatchId", AccessDataType.Int32);
            model.Queries.Add("SelectedItems", new AccessSelect(archive["Enabled"], archive["ProductName"])
                .WhereEqual(archive["BatchId"], "WhichBatch"));
            model.Queries.Add("CombinedItems", new AccessUnion(new AccessSelect(fields["Units"], fields["Batch"]),
                new AccessSelect(archive.Add("Counted", AccessDataType.Int32), archive["BatchId"]), all: true));
            using var app = model.BuildApplication();
            var columns = app.Tables["Items"].Columns;
            var form = app.Forms.Add("Inventory", new AccessDesign("Items", 7200, 1440)
                .Label("Title", "Item", 60, 60, 1200, 360)
                .TextBox("Product", columns["Item"], 1400, 60, 1800, 360)
                .CheckBox("Available", columns["Active"], 3400, 60, 360, 360)
                .Button("Done", "Close", 4000, 60, 1200, 360));
            var report = app.Reports.Add("Listing", new AccessDesign("List", 7200, 1440)
                .Label("Heading", "Items", 60, 60, 1200, 360));
            const string mouse = " MouseDown MouseMove MouseUp";
            const string input = mouse + " KeyDown KeyUp KeyPress";
            const string controls = "Click DoubleClick Enter Exit GotFocus LostFocus" + input;
            const string edit = controls + " BeforeUpdate AfterUpdate";
            string host = "Open Load Close Activate Deactivate Current Resize Error" + input +
                (expanded ? " Unload Filter ApplyFilter" : "");
            var formBindings = Resolve(metadata,
                new("Form", "_FormEvents2", host + " BeforeInsert BeforeUpdate AfterUpdate Delete" +
                    (expanded ? " AfterInsert Dirty Undo" : "")),
                new("Title", "_LabelEvents", "Click DoubleClick" + mouse),
                new("Done", "_CommandButtonEvents", controls),
                new("Available", "_CheckBoxEvents", edit),
                new("Product", "_TextBoxEvents", edit + " Change" + (expanded ? " Dirty Undo" : "")));
            var reportBindings = Resolve(metadata, new Target("Report", "_ReportEvents2", host + (expanded ? " NoData Page" : "")));
            Bind(form, formBindings);
            Bind(report, reportBindings);
            var project = app.GetVbaProject();
            var sources = new[] { "Form_Inventory", "Report_Listing" }.ToDictionary(name => name, name => project.GetModule(name).Source);
            var original = StreamHashes(app);
            var archived = app.Tables["Archive"].Columns;
            form.EditLayout(d => d.Bind(app.Queries["SelectedItems"], new Dictionary<AccessColumn, AccessColumn> {
                [columns["Item"]] = archived["ProductName"], [columns["Active"]] = archived["Enabled"]
            }).FormView(AccessFormView.Single)
                .Label("Note", "Status", 60, 600, 1400, 320));
            report.EditLayout(d => d.Bind(app.Queries["CombinedItems"])
                .GroupBy(columns["Batch"], 420, 420).OrderBy(columns["Units"])
                .Label("Note", "Summary", 60, 600, 1400, 320));
            app.Save(file);
            using var loaded = AccessDocument.Load(file);
            var reopened = loaded.GetVbaProject();
            foreach (var source in sources)
                if (source.Value != reopened.GetModule(source.Key).Source)
                    throw new InvalidDataException($"Changed procedure source in {source.Key}.");
            Check(loaded.Forms["Inventory"], formBindings);
            Check(loaded.Reports["Listing"], reportBindings);
            var eventLinks = AccessAudit.Inspect(loaded).References.Where(r => r.Kind == "event-binding").ToArray();
            if (eventLinks.Length != formBindings.Length + reportBindings.Length ||
                eventLinks.Any(r => r.Status != "resolved" || r.TargetKind != "vba-module" || r.SourceMember == null ||
                    r.TargetName != (r.SourceName == "Inventory" ? "Form_Inventory" : "Report_Listing")) ||
                eventLinks.Select(r => (r.SourceName, r.SourceMember)).Distinct().Count() != eventLinks.Length)
                throw new InvalidDataException("A reopened event did not resolve uniquely to its designer class.");
            CheckSource(loaded, loaded.Forms["Inventory"], "SelectedItems");
            CheckSource(loaded, loaded.Reports["Listing"], "CombinedItems");
            var items = loaded.Tables["Items"].Columns;
            var formLinks = loaded.Dependencies.Where(d => d.SourceObjectId == loaded.Forms["Inventory"].Id &&
                d.Kind == "control-source").Select(d => d.TargetObjectId).ToArray();
            var target = loaded.Tables["Archive"].Columns;
            if (formLinks.Length != 2 || !formLinks.Contains(target["ProductName"].Id) || !formLinks.Contains(target["Enabled"].Id))
                throw new InvalidDataException("Form controls lost their field identities after rebinding.");
            var reportLinks = loaded.Dependencies.Where(d => d.SourceObjectId == loaded.Reports["Listing"].Id).ToArray();
            if (reportLinks.Single(d => d.Kind == "group-source").TargetObjectId != items["Batch"].Id ||
                reportLinks.Single(d => d.Kind == "order-source").TargetObjectId != items["Units"].Id)
                throw new InvalidDataException("Report keys lost their first-projection identities after rebinding.");
            var levels = loaded.Reports["Listing"].Definition!.Children.Where(n => n.NativeKind == 159).ToArray();
            if (loaded.Forms["Inventory"].DefaultView != AccessFormView.Single || levels.Length != 2 ||
                levels[0].GroupSource != "Batch" || levels[1].OrderSource != "Units")
                throw new InvalidDataException("Edited form view or report keys differ.");
            var edited = StreamHashes(loaded);
            var changed = original.Where(p => edited[p.Key] != p.Value).Select(p => p.Key).ToHashSet(StringComparer.Ordinal);
            if (edited.Count != original.Count || !changed.SetEquals(new[] {
                form.StoragePath + "Blob", form.StoragePath + "TypeInfo",
                report.StoragePath + "Blob", report.StoragePath + "TypeInfo"
            })) throw new InvalidDataException("Unexpected application stream changes during layout editing.");

            loaded.Forms["Inventory"].EditLayout(d => d.Bind(loaded.Tables["Items"], new Dictionary<AccessColumn, AccessColumn> {
                [target["ProductName"]] = items["Item"], [target["Enabled"]] = items["Active"]
            })
                .RemoveControl("Note").FormView(AccessFormView.Continuous));
            loaded.Reports["Listing"].EditLayout(d => d.RemoveControl("Note").RemoveGrouping().RemoveOrdering().Unbind());
            using var restored = new MemoryStream();
            loaded.Save(restored);
            restored.Position = 0;
            using var roundTrip = AccessDocument.Load(restored);
            var reversed = StreamHashes(roundTrip);
            if (original.Count != reversed.Count || original.Any(p => reversed[p.Key] != p.Value))
                throw new InvalidDataException("Reversing the layout edits did not restore the original streams.");
            var kinds = formBindings.Concat(reportBindings).Select(e => e.Kind).Distinct().OrderBy(k => k).ToArray();
            if (expanded && !kinds.SequenceEqual(Enum.GetValues<AccessEventKind>()))
                throw new InvalidDataException("Incomplete event kind coverage.");
            results.Add(new { format = format.ToString(), kinds = kinds.Select(k => k.ToString()), formBindings, reportBindings, original, edited, reversed });
        }
        File.WriteAllText(Path.Combine(output, "events.json"), JsonSerializer.Serialize(new {
            librarySha256 = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(library))), results
        }, new JsonSerializerOptions { WriteIndented = true }));
    }

    private static void CheckSource(AccessDocument document, AccessDesigner host, string query) {
        var link = document.Dependencies.Single(d => d.SourceObjectId == host.Id && d.Kind == "record-source");
        if (host.Definition!.RecordSource != query || link.TargetObjectId != document.Queries[query].Id)
            throw new InvalidDataException($"Record source mismatch for {host.Name}.");
    }

    private static Dictionary<string, string> StreamHashes(AccessDocument document) =>
        document.ApplicationStreams.ToDictionary(s => s.Path, s => Convert.ToHexString(SHA256.HashData(s.Payload.GetBytes())));

    private static Binding[] Resolve(string[] metadata, params Target[] targets) =>
        (from target in targets
         from name in target.Events.Split(' ')
         let method = name == "DoubleClick" ? "DblClick" : name
         let prefix = target.Interface + "."
         let entry = metadata.Single(x => x.StartsWith(prefix + method + "(", StringComparison.Ordinal))
         let declaration = entry.Substring(prefix.Length).Replace("VT_I2", "Integer").Replace("VT_R4", "Single")
         select new Binding(target.Receiver, Enum.Parse<AccessEventKind>(name), target.Receiver + "_" + declaration)).ToArray();

    private static void Bind(AccessDesigner host, Binding[] events) {
        host.CodeBehind("Option Compare Database\r\nOption Explicit\r\n" + string.Concat(events.Select(e =>
            $"Private Sub {e.Declaration}\r\n" +
            (e.Kind == AccessEventKind.Error ? "    Response = 1 ' Display the error\r\n" : "") +
            "End Sub\r\n")));
        foreach (var e in events)
            host.BindProcedure(e.Kind, e.Receiver is "Form" or "Report" ? null : e.Receiver);
    }

    private static void Check(AccessDesigner host, Binding[] events) {
        var root = host.Definition!;
        var controls = root.Children.SelectMany(section => section.Children).ToArray();
        if (!controls.Any(c => c.Name == "Note") ||
            root.EventBindings.Count + controls.Sum(c => c.EventBindings.Count) != events.Length)
            throw new InvalidDataException("Edited layout or event count differs.");
        foreach (var e in events) {
            var node = e.Receiver is "Form" or "Report" ? root : controls.Single(c => c.Name == e.Receiver);
            if (node.EventBindings.Single(b => b.Kind == e.Kind).Expression != Procedure)
                throw new InvalidDataException($"Unexpected binding for {e.Declaration}.");
        }
    }

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void LoadTypeLibEx(string file, int registration, out Com.ITypeLib library);

    private static string[] Read(string file) {
        Com.ITypeLib library;
        LoadTypeLibEx(file, 2, out library); // REGKIND_NONE
        var results = new List<string>();
        try {
            for (int i = 0; i < library.GetTypeInfoCount(); i++) {
                string name, doc, help;
                int context;
                library.GetDocumentation(i, out name, out doc, out context, out help);
                if (name is not ("_FormEvents2" or "_ReportEvents2" or "_CommandButtonEvents" or "_LabelEvents" or "_TextBoxEvents" or "_CheckBoxEvents")) continue;
                Com.ITypeInfo info;
                library.GetTypeInfo(i, out info);
                try {
                    IntPtr p;
                    info.GetTypeAttr(out p);
                    Com.TYPEATTR attr;
                    try { attr = Marshal.PtrToStructure<Com.TYPEATTR>(p); }
                    finally { info.ReleaseTypeAttr(p); }
                    for (int j = 0; j < attr.cFuncs; j++) {
                        info.GetFuncDesc(j, out p);
                        try {
                            var func = Marshal.PtrToStructure<Com.FUNCDESC>(p);
                            var names = new string[func.cParams + 1];
                            info.GetNames(func.memid, names, names.Length, out int count);
                            if (count != names.Length) throw new InvalidDataException($"Missing event parameter names in {name}.");
                            var args = new List<string>();
                            for (int k = 0; k < func.cParams; k++) {
                                var address = IntPtr.Add(func.lprgelemdescParam, k * Marshal.SizeOf<Com.ELEMDESC>());
                                var type = Marshal.PtrToStructure<Com.ELEMDESC>(address).tdesc;
                                bool byReference = (VarEnum)type.vt == VarEnum.VT_PTR;
                                if (byReference) type = Marshal.PtrToStructure<Com.TYPEDESC>(type.lpValue);
                                args.Add((byReference ? "ByRef " : "ByVal ") + names[k + 1] + " As " + (VarEnum)type.vt);
                            }
                            results.Add($"{name}.{names[0]}({string.Join(", ", args)})");
                        } finally { info.ReleaseFuncDesc(p); }
                    }
                } finally { Marshal.ReleaseComObject(info); }
            }
        } finally { Marshal.ReleaseComObject(library); }
        return results.ToArray();
    }
}

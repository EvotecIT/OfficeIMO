using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void EditLayout(AccessDesigner host, Action<AccessDesign> edit, CancellationToken cancellation) {
            if (edit == null) throw new ArgumentNullException(nameof(edit));
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            ValidateSourceIdentity(cancellation);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            var layout = ReadEditableLayout(host, native, cancellation, out bool hasClass);
            bool report = Reports.Contains(host);
            bool compact = Profile == AccessFormatProfile.Jet4;
            var blob = native.GetApplicationBlob(host);
            var types = host.Streams.Single(s => s.Path == host.StoragePath + "TypeInfo").Payload.GetBytes();
            var state = AccessNativeDesigner.RestoreIdentities(host.Definition!, layout, types);
            var original = AccessNativeDesigner.Create(report, layout, compact, state);
            if (!original.Blob.SequenceEqual(blob) || !original.TypeInfo.SequenceEqual(types))
                throw new NotSupportedException("The existing layout or control index contains unqualified records.");

            // Preserve the actual table and query identities. The same table may
            // also appear through a query with different fields or parameters.
            var source = layout.Source;
            var query = layout.Query;
            _readingEdits = true;
            try { edit(layout); }
            finally { _readingEdits = false; }
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateSourceIdentity(cancellation);
            if (!report && (layout.ReportHeaderHeight > 0 || layout.OrderField != null || layout.GroupField != null || layout.PageHeaderHeight != 0))
                throw new ArgumentException("Ordering, grouping, page sections and report sections require a report.", nameof(edit));
            layout.Validate(this);
            if (hasClass && (source != layout.Source || query != layout.Query))
                throw new NotSupportedException("Keep the record source unchanged when editing a layout with code-behind.");
            // LayoutState rejects every removed event target, including controls in
            // removed sections and controls replaced under their original names.
            foreach (var name in layout.Removed) state.Remove(name);
            var changed = AccessNativeDesigner.Create(report, layout, compact, state);
            if (changed.Blob.SequenceEqual(blob) && changed.TypeInfo.SequenceEqual(types)) return;

            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.BuildApplicationStreamReplacement(new Dictionary<string, byte[]> {
                    [host.StoragePath + "Blob"] = changed.Blob,
                    [host.StoragePath + "TypeInfo"] = changed.TypeInfo
                }, maximumBytes, cancellation);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, cancellation, "designer.layout");
        }

        // A control can be referenced by an expression, an event procedure or another application object.
        // Require a complete, local reference inventory before changing the control namespace.
        private AccessDesign ReadEditableLayout(AccessDesigner host, AccessNativeDatabase native,
            CancellationToken cancellation, out bool hasClass) {
            if (NativeDatabase is not { SelectedTables: null, DecodeApplicationObjects: true } ||
                Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) ||
                Forms.CatalogStatus != AccessCatalogStatus.Decoded || Reports.CatalogStatus != AccessCatalogStatus.Decoded ||
                Queries.CatalogStatus != AccessCatalogStatus.Decoded || Macros.CatalogStatus != AccessCatalogStatus.Decoded ||
                VbaProject.CatalogStatus != AccessCatalogStatus.Decoded ||
                DataMacros.Count != 0 || Macros.Any(m => !m.HasDefinition))
                throw new NotSupportedException("Use an inert Jet 4 or ACE 12 application without data macros or opaque macros.");
            hasClass = VbaProject.Modules.Count != 0 ||
                ApplicationStreams.Any(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase));
            var project = hasClass ? GetVbaProject(cancellationToken: cancellation) : null;
            var classes = project == null ? null : native.GetVbaHostNames(project);
            if (classes != null && (classes.Count == 0 || classes.Count != project!.Modules.Count))
                throw new NotSupportedException("Layout editing requires all modules to be bound designer classes.");
            foreach (var query in Queries) {
                cancellation.ThrowIfCancellationRequested();
                AccessNativeWriter.RequireRecordProjection(this, query);
            }
            AccessDesign? layout = null;
            foreach (var designer in Forms.Concat(Reports)) {
                cancellation.ThrowIfCancellationRequested();
                string name = (Reports.Contains(designer) ? "Report_" : "Form_") + designer.Name;
                var handlers = classes?.Contains(name) == true ? ReadLayoutHandlers(project!, name, cancellation) : null;
                var current = AccessDesignReader.ReadForEditing(designer, handlers);
                if (handlers != null && handlers.Count != 0)
                    throw new NotSupportedException("Each event procedure must match a designer or control binding.");
                if (designer == host) layout = current;
            }
            return layout ?? throw new InvalidOperationException("The designer is detached.");
        }

        // Only accept the shared writer's exact class prologue and empty event stubs.
        // Never infer that arbitrary VBA is free of dynamic control references.
        private static HashSet<string> ReadLayoutHandlers(OfficeVbaProject project, string name, CancellationToken cancellation) {
            var module = project.GetModule(name);
            var expected = OfficeVbaProject.Create("Database", project.CodePage)
                .AddDocumentModuleWithIdentity(name, "", OfficeVbaText.GetBaseIdentity(module.Source)!, documentClass: true);
            var handlers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            const string prefix = "Private Sub ";
            bool inside = false;
            if (!module.Source.StartsWith(expected.Source, StringComparison.Ordinal))
                throw new NotSupportedException("Unqualified designer class attributes.");
            using var reader = new StringReader(module.Source.Substring(expected.Source.Length));
            while (reader.ReadLine() is string line) {
                cancellation.ThrowIfCancellationRequested();
                line = line.Trim();
                if (line.Length == 0 || line[0] == '\'') continue;
                if (inside && line == "End Sub") {
                    inside = false;
                    continue;
                }
                if (inside || !line.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
                    !line.EndsWith(")", StringComparison.Ordinal))
                    throw new NotSupportedException("Only empty or comment-only event procedures support layout editing.");
                // Match the entire declaration, including argument names and types, to
                // one supported binding. Unmatched declarations block the edit.
                if (!handlers.Add(line.Substring(prefix.Length)))
                    throw new NotSupportedException("Duplicate event procedure.");
                inside = true;
            }
            if (inside || handlers.Count == 0)
                throw new NotSupportedException("A complete bound event procedure is required.");
            return handlers;
        }
    }
}

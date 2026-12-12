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
            var layout = ReadEditableLayout(host, cancellation);
            bool report = Reports.Contains(host);
            bool compact = Profile == AccessFormatProfile.Jet4;
            var blob = native.GetApplicationBlob(host);
            var types = host.Streams.Single(s => s.Path == host.StoragePath + "TypeInfo").Payload.GetBytes();
            var state = AccessNativeDesigner.RestoreIdentities(host.Definition!, layout, types);
            var original = AccessNativeDesigner.Create(report, layout, compact, state);
            if (!original.Blob.SequenceEqual(blob) || !original.TypeInfo.SequenceEqual(types))
                throw new NotSupportedException("The existing layout or control index contains unqualified records.");

            _readingEdits = true;
            try { edit(layout); }
            finally { _readingEdits = false; }
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateSourceIdentity(cancellation);
            if (!report && (layout.ReportHeaderHeight > 0 || layout.OrderField != null || layout.GroupField != null || layout.PageHeaderHeight != 0))
                throw new ArgumentException("Ordering, grouping, page sections and report sections require a report.", nameof(edit));
            layout.Validate(this);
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
        private AccessDesign ReadEditableLayout(AccessDesigner host, CancellationToken cancellation) {
            if (NativeDatabase is not { SelectedTables: null, DecodeApplicationObjects: true } ||
                Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) ||
                Forms.CatalogStatus != AccessCatalogStatus.Decoded || Reports.CatalogStatus != AccessCatalogStatus.Decoded ||
                Queries.CatalogStatus != AccessCatalogStatus.Decoded || Macros.CatalogStatus != AccessCatalogStatus.Decoded ||
                VbaProject.CatalogStatus != AccessCatalogStatus.Decoded || VbaProject.Modules.Count != 0 ||
                ApplicationStreams.Any(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase)) ||
                DataMacros.Count != 0 || Macros.Any(m => !m.HasDefinition))
                throw new NotSupportedException("Use an inert Jet 4 or ACE 12 application without VBA, data macros or opaque macros.");
            foreach (var query in Queries) {
                cancellation.ThrowIfCancellationRequested();
                AccessNativeWriter.RequireCanonicalSelect(this, query);
            }
            AccessDesign? layout = null;
            foreach (var designer in Forms.Concat(Reports)) {
                cancellation.ThrowIfCancellationRequested();
                var current = AccessDesignReader.ReadForEditing(designer);
                if (designer == host) layout = current;
            }
            return layout ?? throw new InvalidOperationException("The designer is detached.");
        }
    }
}

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private bool SupportsApplicationRemoval() =>
            Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 &&
            NativeDatabase is { SelectedTables: null, DecodeApplicationObjects: true } &&
            CatalogStatus == AccessCatalogStatus.Decoded && DataMacros.Count == 0 &&
            Macros.CatalogStatus == AccessCatalogStatus.Decoded &&
            Macros.All(m => AccessMacroCollection.IsBindableName(m.Name) && m.HasDefinition &&
                m.StoragePath != null && m.Streams.Count == 1 && m.Streams[0].Path == m.StoragePath + "Blob") &&
            SystemTables.Any(t => t.Name == "MSysAccessStorage") &&
            !Catalog.Any(entry => entry.Name.StartsWith("MSysNavPane", StringComparison.OrdinalIgnoreCase));

        private bool HasRemovableDesigner() {
            if (!SupportsApplicationRemoval()) return false;
            var modules = new HashSet<string>(VbaProject.ModuleNames, StringComparer.OrdinalIgnoreCase);
            return Forms.Concat(Reports).Any(host => host.Definition is { ExtendedCompact: false } &&
                !host.HasPendingDelta && !modules.Contains(host.VbaClassName));
        }

        private bool HasUnboundMacro() {
            if (Macros.Count == 0 || !SupportsApplicationRemoval()) return false;
            var bound = new HashSet<Guid?>(Dependencies.Where(d => d.Kind == "event-macro").Select(d => d.TargetObjectId));
            return Macros.Any(m => !bound.Contains(m.Id));
        }

        internal void RemoveApplicationObject(AccessApplicationObject target, CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            target.EnsureAttached();
            if (!SupportsApplicationRemoval() || target.StoragePath == null)
                throw new NotSupportedException("Choose a decoded application object in an application without startup macros or desktop navigation.");
            ValidateSourceIdentity(cancellation);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            // Every non-VBA payload must belong to a checked designer or action
            // definition, or be one of the known application directory records.
            var known = new HashSet<string>(StringComparer.Ordinal) {
                "PropData", "Databases/0/Blob", "Databases/\u0003DirData", "Forms/\u0003DirData",
                "Reports/\u0003DirData", "Scripts/\u0003DirData"
            };
            foreach (var item in Forms.Cast<AccessApplicationObject>().Concat(Reports).Concat(Macros))
                foreach (var stream in item.Streams) known.Add(stream.Path);
            if (ApplicationStreams.Any(s => !s.Path.StartsWith("VBA/", StringComparison.Ordinal) && !known.Contains(s.Path)))
                throw new NotSupportedException("An unknown application stream may reference the object.");
            string operation;
            if (target is AccessMacro macro) {
                ValidateLayoutReferences(null, native, cancellation);
                if (Dependencies.Any(d => d.Kind == "event-macro" && d.TargetObjectId == macro.Id))
                    throw new InvalidOperationException("Clear or replace all event bindings to this macro before removing it.");
                operation = "macro.remove";
            } else if (target is AccessDesigner designer) {
                if (designer.Definition is not { ExtendedCompact: false } ||
                    VbaProject.Modules.Any(m => m.Name.Equals(designer.VbaClassName, StringComparison.OrdinalIgnoreCase)))
                    throw new NotSupportedException("Choose a simple designer without code-behind.");
                var layout = ValidateLayoutReferences(designer, native, cancellation)
                    ?? throw new InvalidOperationException("The designer is detached.");
                bool report = Reports.Contains(designer);
                RequireReproducibleLayout(designer, native, layout, report, Profile == AccessFormatProfile.Jet4);
                operation = report ? "report.remove" : "form.remove";
            } else throw new NotSupportedException("Only a form, report or standalone macro can be removed.");
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.RemoveApplicationObject(target, maximumBytes, cancellation);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, cancellation,
                operation, removed: target);
        }
    }
}

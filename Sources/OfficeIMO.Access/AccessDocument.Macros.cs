namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal AccessMacro AddMacro(string name, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            AccessNamedObject.ValidateName(name);
            if (!AccessMacroCollection.IsBindableName(name) ||
                Macros.Any(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique, non-automatic macro name using letters A-Z, digits and underscores.", nameof(name));
            if (Macros.CatalogStatus != AccessCatalogStatus.Decoded || Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Load a Jet 4 or ACE 12 application with a decoded macro catalog.");
            byte[] payload = AccessNativeActionMacro.Write(actions);
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.AddApplicationObject("Scripts", -32766, name, payload, maximumBytes, default);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, default, "macro.add", name, -32766);
            return Macros[name];
        }

        private bool SupportsMacroRemoval() =>
            Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 &&
            NativeDatabase is { SelectedTables: null, DecodeApplicationObjects: true } &&
            CatalogStatus == AccessCatalogStatus.Decoded && DataMacros.Count == 0 &&
            Macros.CatalogStatus == AccessCatalogStatus.Decoded && Macros.Count != 0 &&
            Macros.All(m => AccessMacroCollection.IsBindableName(m.Name) && m.HasDefinition &&
                m.StoragePath != null && m.Streams.Count == 1 && m.Streams[0].Path == m.StoragePath + "Blob") &&
            SystemTables.Any(t => t.Name == "MSysAccessStorage") &&
            !Catalog.Any(entry => entry.Name.StartsWith("MSysNavPane", StringComparison.OrdinalIgnoreCase));

        internal void RemoveMacro(AccessMacro macro, CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            macro.EnsureAttached();
            if (!SupportsMacroRemoval() || Macros.ResolveBinding(macro.Name) != macro)
                throw new NotSupportedException("Choose a decoded standalone macro in an application without startup macros or desktop navigation.");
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
                throw new NotSupportedException("An unknown application stream may reference a macro.");
            ValidateLayoutReferences(null, native, cancellation);
            if (Dependencies.Any(d => d.Kind == "event-macro" && d.TargetObjectId == macro.Id))
                throw new InvalidOperationException("Clear or replace all event bindings to this macro before removing it.");
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.RemoveStandaloneMacro(macro, maximumBytes, cancellation);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, cancellation,
                "macro.remove", removedMacro: macro);
        }

        internal void EditMacro(AccessMacro macro, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            macro.EnsureAttached();
            if (!Macros.Contains(macro) || macro.StoragePath == null || macro.Definition == null ||
                macro.Name.Equals("AutoExec", StringComparison.OrdinalIgnoreCase) || macro.Name.Equals("AutoKeys", StringComparison.OrdinalIgnoreCase) ||
                Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Choose a supported stand-alone non-startup macro in Jet 4 or ACE 12.");
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native macro.");
            byte[] original = native.GetApplicationBlob(macro);
            byte[] changed = AccessNativeActionMacro.Write(actions);
            ReplaceApplicationBlob(macro, native, original, changed, "macro.actions", options, default);
        }
    }
}

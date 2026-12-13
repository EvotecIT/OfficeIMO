namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private bool SupportsMacroCreation() =>
            Macros.CatalogStatus == AccessCatalogStatus.Decoded &&
            (Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 ||
                Profile == AccessFormatProfile.Ace14 && Macros.Count != 0 &&
                NativeDatabase is { SelectedTables: null, DecodeApplicationObjects: true } &&
                Macros.All(m => m.HasDefinition && HasSingleMacroStream(m)) &&
                SystemTables.Any(t => t.Name == "MSysAccessStorage"));

        private static bool HasSingleMacroStream(AccessMacro macro) =>
            macro.StoragePath != null && macro.Streams.Count == 1 && macro.Streams[0].Path == macro.StoragePath + "Blob";

        private bool SupportsMacroEdit(AccessMacro macro) =>
            macro.StoragePath != null && macro.HasDefinition &&
            !macro.Name.Equals("AutoExec", StringComparison.OrdinalIgnoreCase) &&
            !macro.Name.Equals("AutoKeys", StringComparison.OrdinalIgnoreCase) &&
            (Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 ||
                Profile == AccessFormatProfile.Ace14 && HasSingleMacroStream(macro));

        internal AccessMacro AddMacro(string name, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            AccessNamedObject.ValidateName(name);
            if (!AccessMacroCollection.IsBindableName(name) ||
                Macros.Any(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique, non-automatic macro name using letters A-Z, digits and underscores.", nameof(name));
            if (!SupportsMacroCreation())
                throw new NotSupportedException("Load a Jet 4 or ACE 12 application or a complete ACE 14 application with a populated, decoded single-stream macro catalog.");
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

        internal void EditMacro(AccessMacro macro, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            macro.EnsureAttached();
            if (!Macros.Contains(macro) || !SupportsMacroEdit(macro))
                throw new NotSupportedException("Choose a supported non-startup macro in Jet 4, ACE 12 or single-stream ACE 14.");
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

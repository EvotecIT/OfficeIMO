namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal AccessApplicationObject AddMacro(string name, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            AccessNamedObject.ValidateName(name);
            if (name.Equals("AutoExec", StringComparison.OrdinalIgnoreCase) || name.Equals("AutoKeys", StringComparison.OrdinalIgnoreCase) ||
                name.Any(c => !(c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' || c >= '0' && c <= '9' || c == '_')) ||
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

        internal void EditMacro(AccessApplicationObject macro, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            macro.EnsureAttached();
            if (!Macros.Contains(macro) || macro.StoragePath == null || macro.ActionMacro == null ||
                macro.Name.Equals("AutoExec", StringComparison.OrdinalIgnoreCase) || macro.Name.Equals("AutoKeys", StringComparison.OrdinalIgnoreCase) ||
                Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Choose a supported stand-alone non-startup macro in Jet 4 or ACE 12.");
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native macro.");
            byte[] original = native.GetDesignerBlob(macro);
            byte[] changed = AccessNativeActionMacro.Write(actions);
            ReplaceApplicationBlob(macro, native, original, changed, "macro.actions", options, default);
        }
    }
}

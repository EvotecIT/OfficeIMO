namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private bool SupportsMacroCreation() =>
            Macros.CatalogStatus == AccessCatalogStatus.Decoded &&
            (Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 ||
                Profile == AccessFormatProfile.Ace14 &&
                NativeDatabase is { SelectedTables: null, DecodeApplicationObjects: true } &&
                (Macros.Count == 0 ? (_mutation?.ReadProjection ?? NativeDatabase).CanInitializeScripts() : Macros.All(HasSingleMacroStream)) &&
                SystemTables.Any(t => t.Name == "MSysAccessStorage"));

        private static bool HasSingleMacroStream(AccessMacro macro) =>
            macro.StoragePath != null && macro.Streams.Count == 1 && macro.Streams[0].Path == macro.StoragePath + "Blob";

        private void ValidateScriptAppend(AccessDocument candidate) {
            // The directory, permissions and storage slots establish the append layout.
            // Existing action payloads can all be opaque and must remain byte-identical.
            var scripts = candidate.Macros.ToDictionary(m => m.CatalogEntry.NativeId);
            foreach (var original in Macros) {
                if (!scripts.TryGetValue(original.CatalogEntry.NativeId, out var saved) ||
                    original.Name != saved.Name || original.CatalogEntry.NativeParentId != saved.CatalogEntry.NativeParentId ||
                    original.StoragePath != saved.StoragePath || original.HasDefinition != saved.HasDefinition ||
                    !HasSingleMacroStream(saved))
                    throw new InvalidDataException("Adding a macro changed an existing script identity or definition status.");
            }

            var streams = candidate.ApplicationStreams.ToDictionary(s => s.Path, StringComparer.Ordinal);
            const string directory = "Scripts/\u0003DirData";
            bool newDirectory = !ApplicationStreams.Any(s => s.Path == directory);
            if (streams.Count != ApplicationStreams.Count + (newDirectory ? 2 : 1) ||
                !streams.ContainsKey(directory) || newDirectory && (Macros.Count != 0 || candidate.Macros.Count != 1 ||
                    candidate.Macros[0].StoragePath != "Scripts/0/" || !streams.ContainsKey("Scripts/0/Blob")))
                throw new InvalidDataException("Adding a macro must introduce one script payload and its directory entry.");
            foreach (var prior in ApplicationStreams) {
                if (!streams.TryGetValue(prior.Path, out var saved) ||
                    !(prior.Path == directory
                        ? saved.Payload.GetBytes().Take(prior.Payload.Length).SequenceEqual(prior.Payload.GetBytes())
                        : prior.Payload.ContentEquals(saved.Payload)))
                    throw new InvalidDataException("Adding a macro changed existing application storage.");
            }
        }

        private bool SupportsMacroEdit(AccessMacro macro) =>
            macro.StoragePath != null && macro.HasDefinition &&
            !macro.Name.Equals("AutoExec", StringComparison.OrdinalIgnoreCase) &&
            !macro.Name.Equals("AutoKeys", StringComparison.OrdinalIgnoreCase) &&
            (Profile is AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 ||
                Profile == AccessFormatProfile.Ace14 && HasSingleMacroStream(macro));

        internal AccessMacro AddMacro(string name, AccessMacroAction[] actions) =>
            WithApplicationStorage(target => target.AddMacroCore(name, actions), default);

        private AccessMacro AddMacroCore(string name, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            AccessNamedObject.ValidateName(name);
            if (!AccessMacroCollection.IsBindableName(name) ||
                Macros.Any(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique, non-automatic macro name using letters A-Z, digits and underscores.", nameof(name));
            if (!SupportsMacroCreation())
                throw new NotSupportedException("Load a Jet 4 or ACE 12 application or a complete ACE 14 application with a qualified Scripts namespace and single-stream scripts.");
            byte[] payload = AccessNativeActionMacro.Write(actions);
            ValidateSourceIdentity(default);
            var options = new OfficeVbaEditOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaxProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.AddApplicationObject("Scripts", -32766, name, payload, maximumBytes, default);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, options.MaxRecoveryBytes, default, "macro.add", name, -32766);
            return Macros[name];
        }

        internal void EditMacro(AccessMacro macro, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            macro.EnsureAttached();
            if (!Macros.Contains(macro) || !SupportsMacroEdit(macro))
                throw new NotSupportedException("Choose a supported non-startup macro in Jet 4, ACE 12 or single-stream ACE 14.");
            ValidateSourceIdentity(default);
            var options = new OfficeVbaEditOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native macro.");
            byte[] original = native.GetApplicationBlob(macro);
            byte[] changed = AccessNativeActionMacro.Write(actions);
            ReplaceApplicationBlob(macro, native, original, changed, "macro.actions", options, default);
        }
    }
}

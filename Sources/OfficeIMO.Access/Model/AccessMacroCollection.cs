namespace OfficeIMO.Access {
    /// <summary>Standalone Access macros. Reading and writing never invokes an action.</summary>
    public sealed class AccessMacroCollection : AccessObjectCollection<AccessMacro> {
        internal AccessMacroCollection(AccessDocument document) : base(document) { }

        internal static bool IsBindableName(string name) =>
            name.Length > 0 && !name.Equals("AutoExec", StringComparison.OrdinalIgnoreCase) &&
            !name.Equals("AutoKeys", StringComparison.OrdinalIgnoreCase) &&
            name.All(c => c is >= 'A' and <= 'Z' or >= 'a' and <= 'z' or >= '0' and <= '9' or '_');

        // Native catalogs reject ambiguous names. Rebuild on attachment and rollback
        // so designer validation and audits never resolve an event to a detached object.
        private Dictionary<string, AccessMacro>? _bindings;
        internal void InvalidateBindings() => _bindings = null;

        internal AccessMacro? ResolveBinding(string name) {
            if (!IsBindableName(name)) return null;
            _bindings ??= Items.ToDictionary(m => m.Name, StringComparer.OrdinalIgnoreCase);
            return _bindings.TryGetValue(name, out var macro) && macro.HasDefinition ? macro : null;
        }

        /// <summary>Removes an unreferenced standalone macro from a qualified Jet 4 or ACE 12 application.</summary>
        /// <remarks>Removes its logical catalog, permission and storage records. This does not securely erase old pages.</remarks>
        public void Remove(string name, CancellationToken cancellationToken = default) =>
            Document.RemoveApplicationObject(this[name], cancellationToken);

        /// <summary>Creates a non-startup macro in a loaded Jet 4 or ACE 12 application or a qualified ACE 14 Scripts directory, including empty directories and catalogs with only opaque scripts.</summary>
        public AccessMacro Add(string name, params AccessMacroAction[] actions) =>
            Document.AddMacro(name, actions);
    }
}

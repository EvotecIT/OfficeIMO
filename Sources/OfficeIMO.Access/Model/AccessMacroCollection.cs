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

        /// <summary>Creates a non-startup macro in a loaded Jet 4 or ACE 12 application.</summary>
        public AccessMacro Add(string name, params AccessMacroAction[] actions) =>
            Document.AddMacro(name, actions);
    }
}

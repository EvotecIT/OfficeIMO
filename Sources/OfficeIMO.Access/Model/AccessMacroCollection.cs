namespace OfficeIMO.Access {
    /// <summary>Standalone Access macros. Reading and writing never invokes an action.</summary>
    public sealed class AccessMacroCollection : AccessObjectCollection<AccessApplicationObject> {
        internal AccessMacroCollection(AccessDocument document) : base(document) { }

        /// <summary>Creates a non-startup macro in a loaded Jet 4 or ACE 12 application.</summary>
        public AccessApplicationObject Add(string name, params AccessMacroAction[] actions) =>
            Document.AddMacro(name, actions);
    }
}

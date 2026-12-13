namespace OfficeIMO.Access {
    /// <summary>An inert standalone action macro.</summary>
    public sealed class AccessMacro : AccessApplicationObject {
        internal AccessMacro(AccessDocument document, AccessCatalogEntry catalog, string? storagePath)
            : base(document, catalog.Name, catalog, storagePath) { }

        /// <inheritdoc/>
        public override bool HasDefinition => Definition != null;

        /// <summary>Replace the actions of a supported existing stand-alone macro without running it.</summary>
        public void SetActions(params AccessMacroAction[] actions) => Document.EditMacro(this, actions);

        /// <summary>Qualified action-macro definition; null means the action representation remains preserve-only.</summary>
        public AccessActionMacroInfo? Definition { get; internal set; }
    }
}

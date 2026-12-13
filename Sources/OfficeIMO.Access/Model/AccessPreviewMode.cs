namespace OfficeIMO.Access {
    /// <summary>Controls which stored form and report designs are eligible for a static preview. No mode invokes events.</summary>
    public enum AccessPreviewMode {
        /// <summary>Require a supported layout without event bindings or an attached class.</summary>
        RequireEventFree,
        /// <summary>Also allow qualified named macros and matching designer procedures. Ignore all event effects.</summary>
        StoredLayout
    }
}

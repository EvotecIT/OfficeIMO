namespace OfficeIMO.Access {
    /// <summary>Forms or reports in a native Access application.</summary>
    public sealed class AccessDesignerCollection : AccessObjectCollection<AccessDesigner> {
        private readonly bool _report;
        internal AccessDesignerCollection(AccessDocument document, bool report) : base(document) { _report = report; }

        /// <summary>Remove a qualified form or report without code-behind, including its controls and event bindings.</summary>
        /// <remarks>Referenced macros and record sources remain in the database. Removal does not securely erase old pages.</remarks>
        public void Remove(string name, CancellationToken cancellationToken = default) =>
            Document.RemoveApplicationObject(this[name], cancellationToken);

        /// <summary>Creates a designer with a Detail section. Dimensions are in twips (1,440 per inch).</summary>
        public AccessDesigner Add(string name, AccessDesign design) =>
            Document.AddDesigner(_report, name, design ?? throw new ArgumentNullException(nameof(design)));
    }
}

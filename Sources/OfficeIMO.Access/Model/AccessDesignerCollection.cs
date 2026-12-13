namespace OfficeIMO.Access {
    /// <summary>Forms or reports in a native Access application.</summary>
    public sealed class AccessDesignerCollection : AccessObjectCollection<AccessDesigner> {
        private readonly bool _report;
        internal AccessDesignerCollection(AccessDocument document, bool report) : base(document) { _report = report; }

        /// <summary>Removes a form or report with its controls and event bindings.</summary>
        /// <remarks>Macros and record sources it used stay in the database, and old pages are not securely erased.
        /// A designer with attached code is kept unless <paramref name="removeCodeBehind"/> is set; its class and event
        /// handlers are then removed in the same edit. No procedure is compiled or run.</remarks>
        /// <param name="name">Form or report name.</param>
        /// <param name="removeCodeBehind">Also removes the attached class module.</param>
        /// <param name="options">VBA edit limits and signature handling, used when a class is removed.</param>
        /// <param name="cancellationToken">Stops before the edit is applied.</param>
        public void Remove(string name, bool removeCodeBehind = false, OfficeVbaEditOptions? options = null,
            CancellationToken cancellationToken = default) =>
            Document.RemoveApplicationObject(this[name], cancellationToken, removeCodeBehind, options);

        /// <summary>Creates a designer with a Detail section. Dimensions are in twips (1,440 per inch).</summary>
        public AccessDesigner Add(string name, AccessDesign design) =>
            Document.AddDesigner(_report, name, design ?? throw new ArgumentNullException(nameof(design)));
    }
}

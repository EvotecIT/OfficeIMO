namespace OfficeIMO.Access {
    /// <summary>Forms or reports in a native Access application.</summary>
    public sealed class AccessDesignerCollection : AccessObjectCollection<AccessApplicationObject> {
        private readonly bool _report;
        internal AccessDesignerCollection(AccessDocument document, bool report) : base(document) { _report = report; }

        /// <summary>Creates a designer with a Detail section. Dimensions are in twips (1,440 per inch).</summary>
        public AccessApplicationObject Add(string name, AccessDesign design) =>
            Document.AddDesigner(_report, name, design ?? throw new ArgumentNullException(nameof(design)));
    }
}

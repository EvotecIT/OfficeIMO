namespace OfficeIMO.Access {
    /// <summary>An inert form or report with editable designer properties and code-behind.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class AccessDesigner : AccessApplicationObject {
        internal AccessDesigner(AccessDocument document, AccessCatalogEntry catalog, string? storagePath)
            : base(document, catalog.Name, catalog, storagePath) { }

        /// <inheritdoc/>
        public override bool HasDefinition => Definition != null;

        /// <summary>Qualified designer property tree; null means the definition remains opaque.</summary>
        public AccessDesignerNode? Definition { get; internal set; }

        /// <summary>Changes the explicit caption of this form, report or a named label or button in its designer.</summary>
        public void SetCaption(string caption, string? controlName = null, CancellationToken cancellationToken = default) =>
            Document.EditDesigner(this, controlName, null, caption, cancellationToken);

        /// <summary>Binds an existing text box to a field of the form or report's local record source.</summary>
        public void BindTextBox(string controlName, AccessColumn field, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a text box name.", nameof(controlName));
            if (field == null) throw new ArgumentNullException(nameof(field));
            Document.EditDesigner(this, controlName, field, field.Name, cancellationToken);
        }
    }
}

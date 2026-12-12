namespace OfficeIMO.Access {
    /// <summary>An inert form or report with editable designer properties and code-behind.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class AccessDesigner : AccessApplicationObject {
        internal AccessDesigner(AccessDocument document, AccessCatalogEntry catalog, string? storagePath)
            : base(document, catalog.Name, catalog, storagePath) { }

        /// <summary>Default view for a decoded form. Returns null for reports and unrecognized settings.</summary>
        public AccessFormView? DefaultView => Definition?.FormView;

        /// <summary>Validates an inert report layout and captures a reusable plan for explicitly supplied rows.</summary>
        public AccessReportPlan PrepareReport() {
            EnsureAttached();
            if (!Document.Reports.Contains(this)) throw new InvalidOperationException("Select a report.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Report preparation requires Jet 4 or ACE 12.");
            return new AccessReportPlan(this);
        }

        /// <inheritdoc/>
        public override bool HasDefinition => Definition != null;

        /// <summary>Qualified designer property tree; null means the definition remains opaque.</summary>
        public AccessDesignerNode? Definition { get; internal set; }

        /// <summary>Edits controls and adds sections on a simple inert layout. The callback receives a detached layout snapshot.</summary>
        /// <remarks>With bound designer classes containing only supported empty or comment-only event procedures, keep the underlying table and event targets intact. A replacement query must project all referenced fields.</remarks>
        public void EditLayout(Action<AccessDesign> edit, CancellationToken cancellationToken = default) =>
            Document.EditLayout(this, edit, cancellationToken);

        /// <summary>Changes the explicit caption of this form, report or a named label or button in its designer.</summary>
        public void SetCaption(string caption, string? controlName = null, CancellationToken cancellationToken = default) =>
            Document.EditDesigner(this, controlName, null, caption, cancellationToken);

        /// <summary>Sets the form or report width in twips. All controls must fit within the new width.</summary>
        public void SetWidth(int width, CancellationToken cancellationToken = default) =>
            Document.EditGeometry(this, "designer.width", (bytes, limit) =>
                AccessNativeDesigner.Resize(bytes, null, width, limit, cancellationToken), cancellationToken);

        /// <summary>Sets the height of an existing section in twips without moving or clipping its controls.</summary>
        public void SetSectionHeight(AccessSection section, int height, CancellationToken cancellationToken = default) =>
            Document.EditGeometry(this, "designer.height", (bytes, limit) =>
                AccessNativeDesigner.Resize(bytes, section, height, limit, cancellationToken), cancellationToken);

        /// <summary>Moves and resizes a label, text box, check box or button within its section. All dimensions are in twips.</summary>
        public void SetControlBounds(string controlName, int left, int top, int width, int height, CancellationToken cancellationToken = default) =>
            Document.EditGeometry(this, "designer.bounds", (bytes, limit) =>
                AccessNativeDesigner.SetControlBounds(bytes, controlName, left, top, width, height, limit, cancellationToken), cancellationToken);

        /// <summary>Sets a calculation in Detail or a form section, or an aggregate in a report or group footer.</summary>
        public void SetTextBoxExpression(string controlName, AccessExpression expression, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a text box name.", nameof(controlName));
            if (expression == null) throw new ArgumentNullException(nameof(expression));
            Document.EditTextBoxExpression(this, controlName, expression, cancellationToken);
        }

        /// <summary>Binds an existing text box to a field of the form or report's local record source.</summary>
        public void BindTextBox(string controlName, AccessColumn field, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a text box name.", nameof(controlName));
            if (field == null) throw new ArgumentNullException(nameof(field));
            Document.EditDesigner(this, controlName, field, field.Name, cancellationToken);
        }
    }
}

namespace OfficeIMO.Access {
    /// <summary>An inert form or report with editable designer properties and code-behind.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class AccessDesigner : AccessApplicationObject {
        internal AccessDesigner(AccessDocument document, AccessCatalogEntry catalog, string? storagePath)
            : base(document, catalog.Name, catalog, storagePath) { }

        internal string VbaClassName => (CatalogEntry.NativeType == -32768 ? "Form_" : "Report_") + Name;

        internal static bool IsDesignerDelta(AccessStorageStream stream) => stream.Payload.Length != 0 &&
            (stream.Path.EndsWith("/BlobDelta", StringComparison.OrdinalIgnoreCase) ||
             stream.Path.EndsWith("/DeltaBytes", StringComparison.OrdinalIgnoreCase));

        internal AccessDesignerFeatures UnresolvedFeatures { get; set; }
        internal bool HasPendingDelta => Streams.Any(IsDesignerDelta) && Definition?.IncludesDelta != true;

        // The v21 overlay contributes only disjoint properties to the v19 tree.
        // Captions and print settings retain node identities and ordinals, including TypeInfo.
        internal bool CanEditAdditiveBaseProperties => Document.Profile == AccessFormatProfile.Jet4 &&
            Definition is { ExtendedCompact: true, IncludesDelta: true, Caption: not null } root &&
            StoragePath != null && Streams.Count == 4 &&
            Streams.Any(s => s.Path == StoragePath + "Blob") &&
            Streams.Any(s => s.Path == StoragePath + "BlobDelta" && s.Payload.Length != 0) &&
            Streams.Any(s => s.Path == StoragePath + "TypeInfo" && s.Payload.Length != 0) &&
            Streams.Any(s => s.Path == StoragePath + "PropData" && s.Payload.Length == 22 &&
                s.Payload.GetBytes().SequenceEqual(AccessNativeDesigner.EmptyProperties())) &&
            root.DescendantsAndSelf().All(n => n.EventBindings.Count == 0);

        internal bool CanEditCompactProperties => CanEditCompactEvents && HasCompatibleBindings();

        private bool HasCompatibleBindings() {
            bool hasProcedure = false;
            foreach (var binding in Definition!.DescendantsAndSelf().SelectMany(node => node.EventBindings)) {
                if (binding.Expression.Equals("[Event Procedure]", StringComparison.OrdinalIgnoreCase)) hasProcedure = true;
                else if (Document.Macros.ResolveBinding(binding.Expression) == null) return false;
            }
            return hasProcedure == CompactHasModule;
        }

        // The desktop Jet profile has one Long property (HasModule) and no optional trailing property.
        // Null means the carrier is not qualified for a compact event edit.
        internal bool? CompactHasModule {
            get {
                var stream = Streams.FirstOrDefault(s => s.Path == StoragePath + "PropData");
                if (stream == null || stream.Payload.Length != 13) return null;
                var bytes = stream.Payload.GetBytes();
                try { return bytes[AccessNativeDatabase.HostModuleValueOffset(bytes)] == 1; }
                catch (NotSupportedException) { return null; }
            }
        }

        // Reject unrecognized event records so supported insertions can be removed safely.
        internal bool CanEditCompactEvents {
            get {
                if (Document.Profile != AccessFormatProfile.Jet4 ||
                    Definition is not { ExtendedCompact: true, IncludesDelta: false, Caption: not null } root ||
                    StoragePath == null || Streams.Count != 4) return false;
                bool? hasModule = CompactHasModule;
                if (!hasModule.HasValue) return false;
                foreach (var node in root.DescendantsAndSelf()) {
                    if (node.EventBindings.Count != node.Properties.Count(p => AccessNativeDesigner.IsEventCode(p.NativeCode)))
                        return false;
                    foreach (var binding in node.EventBindings) {
                        if ((node != root && string.IsNullOrEmpty(node.Name)) ||
                            (!hasModule.Value && binding.Expression.Equals("[Event Procedure]", StringComparison.OrdinalIgnoreCase)) ||
                            binding.Expression.Equals("[Embedded Macro]", StringComparison.OrdinalIgnoreCase))
                            return false;
                    }
                }
                return Streams.Any(s => s.Path == StoragePath + "Blob") &&
                    Streams.Any(s => s.Path == StoragePath + "BlobDelta" && s.Payload.Length == 0) &&
                    Streams.Any(s => s.Path == StoragePath + "TypeInfo" && s.Payload.Length == 0);
            }
        }

        /// <summary>Default view for a decoded form. Returns null for reports and unrecognized settings.</summary>
        public AccessFormView? DefaultView => Definition?.FormView;

        /// <summary>Validates an inert report layout and captures a reusable plan for explicitly supplied rows.</summary>
        /// <remarks>StoredLayout accepts qualified bindings and ignores their effects. No mode invokes events.</remarks>
        public AccessReportPlan PrepareReport(AccessPreviewMode mode = AccessPreviewMode.RequireEventFree,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            EnsureAttached();
            if (!Document.Reports.Contains(this)) throw new InvalidOperationException("Select a report.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Report preparation requires Jet 4 or ACE 12.");
            return new AccessReportPlan(this, mode, cancellationToken);
        }

        /// <summary>Apply the report's saved margins to a caller-supplied, oriented paper size in twips.</summary>
        /// <remarks>Reads only the margin record. This does not select a printer or qualify the report for layout.</remarks>
        /// <exception cref="NotSupportedException">The report has no qualified margin record or has unapplied designer changes.</exception>
        public AccessReportPageSettings ReadPageSettings(int width, int height) =>
            AccessNativeReportSettings.Read(ReportForPrintSettings(), (width, height));

        /// <summary>Reads the oriented paper size, margins and Detail column settings in twips without consulting a printer.</summary>
        /// <remarks>Supports standard A2 through A6, common US paper sizes and paired metric dimensions. Driver scaling is not applied.</remarks>
        /// <exception cref="NotSupportedException">The report lacks a qualified margin, paper size or orientation record.</exception>
        /// <exception cref="InvalidDataException">The saved print records are inconsistent or leave no printable area.</exception>
        public AccessReportPageSettings ReadPageSettings() =>
            AccessNativeReportSettings.Read(ReportForPrintSettings());

        /// <summary>Updates the saved margins and Detail column layout on a qualified native report.</summary>
        /// <remarks>Retains the saved paper size, orientation and printer. Omit columns to restore single-column printing.</remarks>
        public void SetPageSettings(AccessReportPageSettings settings, CancellationToken cancellationToken = default) {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            var report = ReportForPrintSettings();
            Document.EditGeometry(this, "designer.page-settings", (bytes, _, limit) =>
                AccessNativeDesigner.SetPageSettings(this, bytes, report, settings, limit, cancellationToken), cancellationToken,
                report.IncludesDelta ? AccessNativeDatabase.CompactEdit.AdditivePageSettings : AccessNativeDatabase.CompactEdit.Property);
        }

        /// <summary>Changes the sheet orientation of a supported desktop report.</summary>
        /// <remarks>Preserves the paper code, margins, grid and printer-specific data. The layout must fit the new sheet.</remarks>
        public void SetPageOrientation(OfficePageOrientation orientation, CancellationToken cancellationToken = default) {
            if (orientation is not (OfficePageOrientation.Portrait or OfficePageOrientation.Landscape))
                throw new ArgumentOutOfRangeException(nameof(orientation));
            EditReportModes("designer.page-orientation", (blob, delta, report) =>
                AccessNativeReportSettings.SetOrientation(blob, delta, report, orientation), cancellationToken);
        }

        /// <summary>Changes the standard paper size of a qualified desktop report.</summary>
        /// <remarks>Retains the orientation, margins and column layout. The report must fit the new sheet.
        /// Explicit paper dimensions and nonstandard printer form names are unsupported.</remarks>
        public void SetPaperSize(AccessPaperSize size, CancellationToken cancellationToken = default) {
            if (!Enum.IsDefined(typeof(AccessPaperSize), size)) throw new ArgumentOutOfRangeException(nameof(size));
            EditReportModes("designer.paper-size", (blob, delta, report) =>
                AccessNativeReportSettings.SetPaperSize(blob, delta, report, size), cancellationToken);
        }

        private void EditReportModes(string operation, Func<byte[], byte[]?, AccessDesignerNode, byte[]> edit,
            CancellationToken cancellationToken) {
            var report = ReportForPrintSettings();
            if (AccessNativeDesigner.HasReportTextBoxTemplate(report) ||
                report is { ExtendedCompact: true, IncludesDelta: false, RecordSource: not null } && CanEditCompactProperties) {
                Document.EditGeometry(this, operation, (blob, _, limit) =>
                    AccessNativeDesigner.EditBoundReportModes(this, blob, edit, limit, cancellationToken), cancellationToken);
                return;
            }
            Document.EditGeometry(this, operation, (blob, delta, _) =>
                edit(blob, delta, report), cancellationToken,
                AccessNativeDatabase.CompactEdit.DesktopReportGeometry);
        }

        private AccessDesignerNode ReportForPrintSettings() {
            EnsureAttached();
            if (!Document.Reports.Contains(this)) throw new InvalidOperationException("Select a report.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) ||
                Definition == null || HasPendingDelta)
                throw new NotSupportedException("Print settings require a decoded Jet 4 or ACE 12 report without unresolved designer changes.");
            return Definition;
        }

        /// <inheritdoc/>
        public override bool HasDefinition => Definition != null;

        /// <summary>Qualified designer property tree; null means the definition remains opaque.</summary>
        public AccessDesignerNode? Definition { get; internal set; }

        /// <summary>Edits controls and adds sections on a simple inert layout. Qualified desktop Jet layouts support static label edits and insertion, removal or replacement of multiple Detail text boxes and trailing combo boxes. Controls with events cannot be removed or replaced. The callback receives a detached layout snapshot.</summary>
        /// <remarks>With bound designer classes containing only supported event procedures (optional Option Compare Database and Option Explicit, comments and at most one literal assignment to Cancel, KeyCode, KeyAscii or Response per handler), keep event targets intact. Map each referenced field explicitly when changing tables.</remarks>
        public void EditLayout(Action<AccessDesign> edit, CancellationToken cancellationToken = default) =>
            Document.EditLayout(this, edit, cancellationToken);

        /// <summary>Returns the stored keyboard order within a form section.</summary>
        /// <exception cref="NotSupportedException">The form lacks an unambiguous order or has unsupported sections or controls.</exception>
        public IReadOnlyList<string> GetTabOrder(AccessSection section = AccessSection.Detail) {
            EnsureAttached();
            int kind = section switch {
                AccessSection.Detail => 152,
                AccessSection.FormHeader => 153,
                AccessSection.FormFooter => 154,
                _ => throw new ArgumentOutOfRangeException(nameof(section))
            };
            if (Definition is not { NativeKind: 150, IncludesDelta: false } root || HasPendingDelta ||
                Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Read tab order from a Jet 4 or ACE 12 form without pending layout changes.");
            if (root.ExtendedCompact && section != AccessSection.Detail ||
                root.Children.Count(c => c.NativeKind == kind) != 1)
                throw new NotSupportedException("Choose a supported section on the form.");
            var inputs = root.ExtendedCompact ? AccessNativeDesigner.DesktopInputs(root)
                : AccessNativeDesigner.OrderedInputs(root.Children.Single(c => c.NativeKind == kind), desktop: false);
            return Array.AsReadOnly(inputs.Select(input => input.Name!).ToArray());
        }

        /// <summary>Changes the explicit caption of this form, report or a named label or button in its designer.</summary>
        public void SetCaption(string caption, string? controlName = null, CancellationToken cancellationToken = default) =>
            Document.EditCaption(this, controlName, caption, cancellationToken);

        private AccessNativeDatabase.CompactEdit GeometryEdit => Definition switch {
            { NativeKind: 151, RecordSource: null } root when root.Children.FirstOrDefault()?.NativeKind == 100 =>
                AccessNativeDatabase.CompactEdit.DesktopReportGeometry,
            { } root when AccessNativeDesigner.HasReportTextBoxTemplate(root) =>
                AccessNativeDatabase.CompactEdit.ExpandedReportGeometry,
            _ => AccessNativeDatabase.CompactEdit.Property
        };

        private void Resize(AccessSection? section, int size, CancellationToken cancellationToken) {
            var edit = Definition is { NativeKind: 150, RecordSource: null } root &&
                root.Properties.Any(p => p.NativeCode == 377) && root.Children.Count == 1
                ? AccessNativeDatabase.CompactEdit.EmptyFormSize : GeometryEdit;
            Document.EditGeometry(this, section.HasValue ? "designer.height" : "designer.width", (bytes, _, limit) =>
                AccessNativeDesigner.Resize(bytes, section, size, limit, cancellationToken, edit, Document.Profile), cancellationToken, edit);
        }

        /// <summary>Sets the form or report width in twips. All controls must fit within the new width.</summary>
        public void SetWidth(int width, CancellationToken cancellationToken = default) =>
            Resize(null, width, cancellationToken);

        /// <summary>Sets the height of an existing section in twips without moving or clipping its controls.</summary>
        public void SetSectionHeight(AccessSection section, int height, CancellationToken cancellationToken = default) =>
            Resize(section, height, cancellationToken);

        /// <summary>Moves and resizes a label, text box, check box, button or qualified compact combo box within its section. ACE 12 embedded images can move at their original size. All dimensions are in twips.</summary>
        public void SetControlBounds(string controlName, int left, int top, int width, int height, CancellationToken cancellationToken = default) {
            var edit = GeometryEdit;
            Document.EditGeometry(this, "designer.bounds", (bytes, delta, limit) =>
                AccessNativeDesigner.SetControlBounds(bytes, controlName, left, top, width, height, limit, cancellationToken,
                    edit, delta, Document.Profile), cancellationToken, edit);
        }

        /// <summary>Sets a calculation in Detail, a form or page section, or an aggregate in a report or group footer.</summary>
        public void SetTextBoxExpression(string controlName, AccessExpression expression, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a text box name.", nameof(controlName));
            if (expression == null) throw new ArgumentNullException(nameof(expression));
            Document.EditTextBoxExpression(this, controlName, expression, cancellationToken);
        }

        /// <summary>Changes the two-column lookup of a table-bound form combo box without changing its bound field.</summary>
        /// <remarks>Choose a local Int32 or AutoNumber key and a Short Text display field from the same table.
        /// The row source is stored without running a query.</remarks>
        public void SetComboBoxRowSource(string controlName, AccessColumn valueField, AccessColumn displayField,
            CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a combo box name.", nameof(controlName));
            if (valueField == null) throw new ArgumentNullException(nameof(valueField));
            if (displayField == null) throw new ArgumentNullException(nameof(displayField));
            Document.EditComboBoxRowSource(this, controlName, valueField, displayField, cancellationToken);
        }

#pragma warning disable RS0026 // The required binding is a table column or a query output name.
        /// <summary>Binds an existing text box to a field of the form or report's local record source. Desktop Jet forms with control defaults require an absent NameMap.</summary>
        public void BindTextBox(string controlName, AccessColumn field, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a text box name.", nameof(controlName));
            if (field == null) throw new ArgumentNullException(nameof(field));
            Document.BindTextBox(this, controlName, field, null, cancellationToken);
        }

        /// <summary>Rebinds an existing text box to a named output of its saved query, including repeated aggregate inputs.</summary>
        public void BindTextBox(string controlName, string outputName, CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a text box name.", nameof(controlName));
            if (string.IsNullOrWhiteSpace(outputName)) throw new ArgumentException("Supply the saved query output name.", nameof(outputName));
            Document.BindTextBox(this, controlName, null, outputName, cancellationToken);
        }
#pragma warning restore RS0026
    }
}

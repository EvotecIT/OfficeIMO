using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    /// <summary>An inert form or report with editable designer properties and code-behind.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class AccessDesigner : AccessApplicationObject {
        internal AccessDesigner(AccessDocument document, AccessCatalogEntry catalog, string? storagePath)
            : base(document, catalog.Name, catalog, storagePath) { }

        internal bool HasCodeBehind => Document.VbaProject.Modules.Any(m => m.Name.Equals(VbaClassName, StringComparison.OrdinalIgnoreCase));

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
        /// <remarks>No mode invokes events or reads records.</remarks>
        public AccessReportPlan PrepareReport(AccessPreviewOptions? options = null, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            EnsureAttached();
            if (!Document.Reports.Contains(this)) throw new InvalidOperationException("Select a report.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Report preparation requires Jet 4 or ACE 12.");
            return new AccessReportPlan(this, AccessPreviewOptions.ForReport(options), cancellationToken);
        }

        /// <summary>Applies the report's saved margins to a sheet size, already oriented.</summary>
        /// <remarks>Reads only the margin record. This does not select a printer or qualify the report for layout.</remarks>
        /// <exception cref="NotSupportedException">The report has no qualified margin record or has unapplied designer changes.</exception>
        public AccessReportPageSettings ReadPageSettings(OfficePageSize pageSize) =>
            AccessNativeReportSettings.Read(ReportForPrintSettings(),
                (AccessTwips.Positive(pageSize.Width, nameof(pageSize)), AccessTwips.Positive(pageSize.Height, nameof(pageSize))));

        /// <summary>Reads the oriented paper size, margins and Detail column settings without consulting a printer.</summary>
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

        /// <summary>Adds or removes controls and sections and changes the record source, grouping or tab order.</summary>
        /// <remarks>The callback receives a detached copy of the layout. Use Controls and Sections to change existing captions, positions, bindings and sizes.
        /// Qualified desktop Jet layouts support static labels, Detail text boxes and trailing combo boxes. Controls with events cannot be removed or replaced, and event procedures must keep their targets.</remarks>
        /// <exception cref="NotSupportedException">The stored layout contains settings that cannot be rewritten without loss.</exception>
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

        /// <summary>Title of the form or report, or null when the designer stores none.</summary>
        /// <remarks>Set it only on a designer that already stores a caption.</remarks>
        public string? Caption {
            get => Definition?.Caption;
            set => Document.EditCaption(this, null, value ?? throw new ArgumentNullException(nameof(value)), default);
        }

        /// <summary>Width of the form or report, or null when the designer stores none. All controls must fit within a new width.</summary>
        public OfficeLength? Width {
            get => Definition?.Width;
            set => Resize(null, AccessTwips.Positive(value ?? throw new ArgumentNullException(nameof(value)), nameof(value)));
        }

        /// <summary>Sections of the form or report, in stored order.</summary>
        public AccessDesignerSectionCollection Sections => new(this);

        /// <summary>Named controls in all sections, in stored order.</summary>
        public AccessDesignerControlCollection Controls => new(this);

        internal AccessNativeDatabase.CompactEdit GeometryEdit => Definition switch {
            { NativeKind: 151, RecordSource: null } root when root.Children.FirstOrDefault()?.NativeKind == 100 =>
                AccessNativeDatabase.CompactEdit.DesktopReportGeometry,
            { } root when AccessNativeDesigner.HasReportTextBoxTemplate(root) =>
                AccessNativeDatabase.CompactEdit.ExpandedReportGeometry,
            _ => AccessNativeDatabase.CompactEdit.Property
        };

        internal void Resize(AccessSection? section, int size, CancellationToken cancellationToken = default) {
            var edit = Definition is { NativeKind: 150, RecordSource: null } root &&
                root.Properties.Any(p => p.NativeCode == 377) && root.Children.Count == 1
                ? AccessNativeDatabase.CompactEdit.EmptyFormSize : GeometryEdit;
            Document.EditGeometry(this, section.HasValue ? "designer.height" : "designer.width", (bytes, _, limit) =>
                AccessNativeDesigner.Resize(bytes, section, size, limit, cancellationToken, edit, Document.Profile), cancellationToken, edit);
        }
    }
}

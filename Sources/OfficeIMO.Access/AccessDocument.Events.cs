namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void SetClickMacro(AccessDesigner host, string controlName, AccessMacroAction[] actions) {
            EnsureMutationAllowed();
            ValidateVbaHost(host);
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a label name.", nameof(controlName));
            if (Profile != AccessFormatProfile.Ace14 || !Forms.Contains(host))
                throw new NotSupportedException("Embedded Click actions require an ACE 14 form.");
            byte[] macro = AccessNativeActionMacro.Write(actions);
            ValidateSourceIdentity(default);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form.");
            EditDesignerString(host, native, controlName, 126, "[Embedded Macro]", "event.macro",
                ApplicationEditOptions(), default, macro);
        }

        internal void SetEventBinding(AccessDesigner host, AccessEventKind eventKind, string? expression, string? controlName,
            OfficeVbaEditOptions? options, CancellationToken cancellation, bool verifyProcedure = false) {
            EnsureMutationAllowed(); cancellation.ThrowIfCancellationRequested(); ValidateVbaHost(host); ValidateSourceIdentity(cancellation);
            if (expression != null && (expression.IndexOf('\0') >= 0 || expression.Length > 4096))
                throw new ArgumentException("An event binding must be a bounded non-null expression.", nameof(expression));
            if (string.Equals(expression, "[Embedded Macro]", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("Use SetClickMacro for embedded label actions.");
            ushort code = AccessNativeDesigner.EventCode(eventKind, controlName);
            AccessNativeDatabase native = _mutation?.ReadProjection ?? NativeDatabase
                ?? throw new NotSupportedException("Event authoring requires an existing native application.");
            if (string.Equals(expression, "[Event Procedure]", StringComparison.OrdinalIgnoreCase)) {
                byte[] properties = native.GetVbaHostProperties(host);
                if (properties[AccessNativeDatabase.HostModuleValueOffset(properties)] != 1)
                    throw new InvalidOperationException("Create code-behind before binding an event procedure.");
            }
            options ??= ApplicationEditOptions();
            string? requiredHandler = null;
            if (verifyProcedure) {
                var root = host.Definition ?? throw new NotSupportedException("A decoded designer is required.");
                requiredHandler = AccessNativeDesigner.LayoutProcedure(AccessNativeDesigner.ResolveTarget(root, controlName), code);
            }
            EditDesignerString(host, native, controlName, code, expression, "event.set", options, cancellation, requiredHandler: requiredHandler);
        }

        private byte[] GetDesignerBlob(AccessDesigner host, AccessNativeDatabase native,
            AccessNativeDatabase.CompactEdit edit, OfficeVbaEditOptions options, CancellationToken cancellation, string? requiredHandler = null) {
            var blob = native.GetApplicationBlob(host, edit);
            if (requiredHandler != null || (host.Definition is { ExtendedCompact: true } && host.CompactHasModule == true)) {
                // Check the existing document class and its native identity. Event edits
                // only change designer records and never rewrite the source or compile it.
                var project = GetVbaProject(new OfficeVbaReadOptions {
                    MaxProjectBytes = options.MaxProjectBytes,
                    MaxExpandedBytes = options.MaxExpandedBytes
                }, cancellation);
                if (!native.GetVbaHostNames(project).Contains(host.VbaClassName))
                    throw new NotSupportedException("The designer has no matching document class.");
                if (requiredHandler != null) {
                    var handlers = ReadLayoutHandlers(project, host.VbaClassName, cancellation);
                    if (!handlers.Contains(requiredHandler))
                        throw new InvalidOperationException($"Expected Private Sub {requiredHandler} in {host.VbaClassName}.");
                } else if (edit == AccessNativeDatabase.CompactEdit.Property) {
                    AccessDesignReader.ValidateCompactHandlers(host, ReadLayoutHandlers(project, host.VbaClassName, cancellation));
                }
            }
            return blob;
        }

        internal AccessDesigner AddDesigner(bool report, string name, AccessDesign layout) {
            EnsureMutationAllowed();
            // A design refers to tables and queries of this document. Only its encoded form can be tried on a copy.
            ValidateNewDesigner(report, name, layout);
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Load a Jet 4 or ACE 12 application with a decoded catalog.");
            var design = AccessNativeDesigner.Create(report, layout, Profile == AccessFormatProfile.Jet4);
            return WithApplicationStorage(target => target.AddDesignerCore(report, name, design.Blob, design.TypeInfo), default);
        }

        private void ValidateNewDesigner(bool report, string name, AccessDesign layout) {
            AccessDesign.ValidateName(name);
            var objects = report ? Reports : Forms;
            if (objects.Any(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique object name.", nameof(name));
            if (!report && (layout.DetailKeptTogether || layout.ReportHeaderHeight > 0 || layout.OrderField != null || layout.GroupField != null || layout.PageHeaderHeight > 0))
                throw new ArgumentException("Detail pagination, ordering, grouping, page sections and report sections require a report.", nameof(layout));
            layout.Validate(this);
        }

        private AccessDesigner AddDesignerCore(bool report, string name, byte[] blob, byte[] typeInfo) {
            EnsureMutationAllowed();
            var objects = report ? Reports : Forms;
            if (objects.CatalogStatus != AccessCatalogStatus.Decoded || Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Load a Jet 4 or ACE 12 application with a decoded catalog.");
            ValidateSourceIdentity(default);
            var options = ApplicationEditOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaxProjectBytes));
            short type = (short)(report ? -32764 : -32768);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.AddApplicationObject(report ? "Reports" : "Forms", type, name, blob, maximumBytes, default, typeInfo);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, options.MaxRecoveryBytes, default,
                report ? "report.add" : "form.add", name, type);
            return objects[name];
        }

        internal void EditGeometry(AccessDesigner host, string operation, Func<byte[], byte[]?, int, byte[]> edit,
            CancellationToken cancellation, AccessNativeDatabase.CompactEdit compactEdit = AccessNativeDatabase.CompactEdit.Property) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Editing designer dimensions requires Jet 4 or ACE 12.");
            ValidateSourceIdentity(cancellation);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form or report.");
            var options = ApplicationEditOptions();
            ValidateNativeApplicationMutation(options);
            var blob = GetDesignerBlob(host, native, compactEdit, options, cancellation);
            byte[]? delta = null;
            if (compactEdit == AccessNativeDatabase.CompactEdit.EmptyFormSize)
                AccessDesignReader.ValidateEmptyDesktopForm(host);
            bool expandedReport = compactEdit == AccessNativeDatabase.CompactEdit.ExpandedReportGeometry;
            if (expandedReport) host.PrepareReport(cancellationToken: cancellation);
            bool desktopReport = compactEdit == AccessNativeDatabase.CompactEdit.DesktopReportGeometry;
            if (desktopReport) {
                AccessDesignReader.ReadUnboundReport(host);
                if (host.Definition!.IncludesDelta) {
                    var path = host.StoragePath + "BlobDelta";
                    delta = host.Streams.Single(s => s.Path == path).Payload.GetBytes();
                    if (!native.ApplicationStreamEquals(path, delta))
                        throw new InvalidDataException("The saved report overlay changed.");
                }
            }
            var changed = edit(blob, delta, native.MaxCatalogObjects);
            if (desktopReport) {
                AccessNativeDesigner.ValidateDesktopGeometry(changed, delta, native.MaxCatalogObjects, cancellation);
                if (delta != null && native.ApplicationStreamEquals(host.StoragePath + "BlobDelta", delta)) delta = null;
            }
            ReplaceApplicationBlob(host, native, blob, changed, operation, options, cancellation, delta,
                resizedReport: expandedReport ? host.Name : null);
        }

        internal void EditTextBoxExpression(AccessDesigner host, string controlName, AccessExpression expression,
            CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) || host.Definition is not AccessDesignerNode root)
                throw new NotSupportedException("Editing calculated text boxes requires a decoded Jet 4 or ACE 12 layout.");
            ValidateSourceIdentity(cancellation);
            var fields = AccessDesign.ResolveFields(this, root.RecordSource);
            var matches = root.Children.SelectMany(section => section.Children
                .Where(c => string.Equals(c.Name, controlName, StringComparison.OrdinalIgnoreCase))
                .Select(control => (section, control))).ToArray();
            if (matches.Length != 1 || matches[0].control.NativeKind != 109)
                throw new ArgumentException("Choose a unique text box in a report or form section.", nameof(controlName));
            var role = matches[0].section.NativeKind switch {
                152 => AccessSection.Detail,
                153 when Forms.Contains(host) => AccessSection.FormHeader,
                154 when Forms.Contains(host) => AccessSection.FormFooter,
                154 when Reports.Contains(host) => AccessSection.ReportFooter,
                155 when Reports.Contains(host) => AccessSection.PageHeader,
                156 when Reports.Contains(host) => AccessSection.PageFooter,
                158 when Reports.Contains(host) && root.Children.Count(c => c.GroupSource != null) == 1 => AccessSection.GroupFooter,
                _ => throw new NotSupportedException("Choose Detail, a form or page header or footer, a single group footer or a report footer.")
            };
            AccessDesign.ValidateCalculation(expression, role);
            AccessDesign.ValidateCalculationFields(expression, fields, controlName, role);
            var references = new HashSet<string>(expression.Fields.Concat(expression.AggregateFields), StringComparer.OrdinalIgnoreCase);
            if (root.DescendantsAndSelf().Any(n => n.Name != null && references.Contains(n.Name)))
                throw new NotSupportedException("A calculated field name conflicts with a section or control name.");
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form or report.");
            EditDesignerString(host, native, controlName, 27, expression.Source, "designer.expression",
                ApplicationEditOptions(), cancellation);
        }

        private AccessNativeDatabase RequireEditableDesigner(AccessDesigner host, CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 or AccessFormatProfile.Ace14))
                throw new NotSupportedException("Designer edits require a Jet 4 or ACE 12 or 14 application.");
            return _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form or report.");
        }

        internal void EditCaption(AccessDesigner host, string? controlName, string text, CancellationToken cancellation) {
            var native = RequireEditableDesigner(host, cancellation);
            AccessDesign.ValidateCaption(text);
            EditDesignerString(host, native, controlName, 17, text, "designer.caption", ApplicationEditOptions(), cancellation);
        }

        internal void BindTextBox(AccessDesigner host, string controlName, AccessColumn? field, string? outputName,
            CancellationToken cancellation) {
            var native = RequireEditableDesigner(host, cancellation);
            if (Reports.Contains(host) && host.Definition?.Children.Any(section => section.NativeKind is 154 or 155 or 156 &&
                section.Children.Any(c => string.Equals(c.Name, controlName, StringComparison.OrdinalIgnoreCase))) == true)
                throw new NotSupportedException("Use an aggregate expression in the report footer or a page expression in page sections.");
            var fields = AccessDesign.ResolveFields(this, host.Definition?.RecordSource, requireQuery: outputName != null);
            var output = outputName != null ? fields.Resolve(outputName) : fields.Resolve(field!);
            field = output.Column;
            field.EnsureAttached();
            if (field.Document != this || !Tables.Contains(field.Table) || field.Table.IsLinked ||
                field.Name.StartsWith("=", StringComparison.Ordinal))
                throw new ArgumentException("Choose a local field from the record source.", nameof(field));
            AccessDesign.ValidateCaption(output.Name);
            if (!AccessDesign.SupportsTextBox(output.Type) ||
                (Profile == AccessFormatProfile.Ace14 && output.Type is not
                    (AccessDataType.ShortText or AccessDataType.Int32 or AccessDataType.AutoNumber)))
                throw new ArgumentException("Choose a supported field from the record source.", nameof(field));
            if (output.Name != field.Name) AccessDesign.ValidateBindingName(output.Name);
            EditDesignerString(host, native, controlName, 27, output.Name, "designer.bind", ApplicationEditOptions(), cancellation);
        }

        internal void EditComboBoxRowSource(AccessDesigner host, string controlName, AccessColumn valueField,
            AccessColumn displayField, CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            if (host.Definition is { NativeKind: 150, ExtendedCompact: false }) {
                EditLayout(host, design => {
                    if (!design.ComboSources.ContainsKey(controlName))
                        throw new NotSupportedException("Choose a combo box bound to an Int32 field.");
                    AccessNativeDesigner.ComboSource(this, valueField, displayField);
                    design.ComboSources[controlName] = (valueField, displayField);
                }, cancellation);
                return;
            }
            if (!host.CanEditCompactProperties || host.Definition is not { NativeKind: 150 } root)
                throw new NotSupportedException("Choose a compact Jet form with control defaults and no pending changes.");
            AccessNativeDesigner.RequireDesktopTextSource(root);
            var sql = AccessNativeDesigner.ComboSource(this, valueField, displayField);
            var layout = AccessNativeDesigner.ReadDesktopLayout(host);
            if (!layout.Controls.Any(c => c.Kind == 111 && c.Name.Equals(controlName, StringComparison.OrdinalIgnoreCase)
                && c.Field?.DataType == AccessDataType.Int32))
                throw new NotSupportedException("Choose a combo box bound to an Int32 field.");
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form.");
            EditDesignerString(host, native, controlName, 91, sql, "designer.combo-source", ApplicationEditOptions(), cancellation);
        }

        private void EditDesignerString(AccessDesigner host, AccessNativeDatabase native, string? controlName,
            ushort code, string? expression, string operation, OfficeVbaEditOptions options, CancellationToken cancellation, byte[]? clickMacro = null,
            string? requiredHandler = null) {
            ValidateSourceIdentity(cancellation);
            ValidateNativeApplicationMutation(options);
            var edit = code == 17 && host.CanEditAdditiveBaseProperties ? AccessNativeDatabase.CompactEdit.AdditiveCaption :
                code is 17 or 27 or 91 ? AccessNativeDatabase.CompactEdit.Property :
                AccessNativeDesigner.IsEventCode(code) ? AccessNativeDatabase.CompactEdit.Event : AccessNativeDatabase.CompactEdit.None;
            byte[] blob = GetDesignerBlob(host, native, edit, options, cancellation, requiredHandler);
            if (code == 27 && host.Definition is { ExtendedCompact: true } root) {
                AccessNativeDesigner.RequireDesktopTextSource(root);
                var layout = AccessNativeDesigner.ReadDesktopLayout(host);
                if (!layout.Controls.Any(c => c.Kind == 109 && c.Name.Equals(controlName, StringComparison.OrdinalIgnoreCase)))
                    throw new NotSupportedException("Choose a bound or calculated desktop text box in Detail.");
            }
            byte[] changed = AccessNativeDesigner.ReplaceString(blob, controlName, code, expression,
                native.MaxCatalogObjects, native.MaxMetadataBytes, cancellation, clickMacro);
            ReplaceApplicationBlob(host, native, blob, changed, operation, options, cancellation);
        }

        private void ReplaceApplicationBlob(AccessApplicationObject host, AccessNativeDatabase native, byte[] blob,
            byte[] changed, string operation, OfficeVbaEditOptions options, CancellationToken cancellation, byte[]? delta = null,
            string? resizedReport = null) {
            if (blob.SequenceEqual(changed)) return;
            if (resizedReport == null && host is AccessDesigner { Definition: { NativeKind: 151 } root } &&
                operation is "designer.width" or "designer.height" or "designer.bounds" or "designer.layout" &&
                root.Properties.Any(p => p.NativeCode == 189))
                AccessNativeDesigner.CheckSavedPrintLayout(changed, native.MaxCatalogObjects, cancellation);
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaxProjectBytes));
            var replacements = new Dictionary<string, byte[]> { [host.StoragePath + "Blob"] = changed };
            if (delta != null) replacements.Add(host.StoragePath + "BlobDelta", delta);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.BuildApplicationStreamReplacement(replacements, maximumBytes, cancellation);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, options.MaxRecoveryBytes, cancellation, operation, resizedReport: resizedReport);
        }
    }
}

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
                new OfficeVbaWriteOptions(), default, macro);
        }

        internal void SetEventBinding(AccessDesigner host, AccessEventKind eventKind, string? expression, string? controlName,
            OfficeVbaWriteOptions? options, CancellationToken cancellation) {
            EnsureMutationAllowed(); cancellation.ThrowIfCancellationRequested(); ValidateVbaHost(host); ValidateSourceIdentity(cancellation);
            if (expression != null && (expression.IndexOf('\0') >= 0 || expression.Length > 4096))
                throw new ArgumentException("An event binding must be a bounded non-null expression.", nameof(expression));
            if (string.Equals(expression, "[Embedded Macro]", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("Use SetClickMacro for embedded label actions.");
            if ((eventKind == AccessEventKind.Open) != (controlName == null))
                throw new ArgumentException("Open binds the form/report; Click and AfterUpdate require a named control.", nameof(controlName));
            ushort code = eventKind switch {
                AccessEventKind.Open => (ushort)77, AccessEventKind.Click => (ushort)126,
                AccessEventKind.AfterUpdate => (ushort)86, _ => throw new ArgumentOutOfRangeException(nameof(eventKind))
            };
            AccessNativeDatabase native = _mutation?.ReadProjection ?? NativeDatabase
                ?? throw new NotSupportedException("Event authoring requires an existing native application.");
            if (string.Equals(expression, "[Event Procedure]", StringComparison.OrdinalIgnoreCase)) {
                byte[] properties = native.GetVbaHostProperties(host);
                if (properties[AccessNativeDatabase.HostModuleValueOffset(properties)] != 1)
                    throw new InvalidOperationException("Create code-behind before binding an event procedure.");
            }
            EditDesignerString(host, native, controlName, code, expression, "event.set", options ?? new OfficeVbaWriteOptions(), cancellation);
        }

        internal AccessDesigner AddDesigner(bool report, string name, AccessDesign layout) {
            EnsureMutationAllowed();
            AccessDesign.ValidateName(name);
            var objects = report ? Reports : Forms;
            if (objects.Any(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique object name.", nameof(name));
            if (!report && layout.GroupField != null) throw new ArgumentException("Grouping requires a report.", nameof(layout));
            layout.Validate(this);
            if (objects.CatalogStatus != AccessCatalogStatus.Decoded || Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Load a Jet 4 or ACE 12 application with a decoded catalog.");
            ValidateSourceIdentity(default);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            var design = AccessNativeDesigner.Create(report, layout, Profile == AccessFormatProfile.Jet4);
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            short type = (short)(report ? -32764 : -32768);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.AddApplicationObject(report ? "Reports" : "Forms", type, name, design.Blob, maximumBytes, default, design.TypeInfo);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, default,
                report ? "report.add" : "form.add", name, type);
            return objects[name];
        }

        internal void SetControlBounds(AccessDesigner host, string controlName, int left, int top, int width, int height,
            CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a control name.", nameof(controlName));
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Control positioning requires Jet 4 or ACE 12.");
            ValidateSourceIdentity(cancellation);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form or report.");
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var blob = native.GetApplicationBlob(host);
            var changed = AccessNativeDesigner.SetControlBounds(blob, controlName, left, top, width, height, native.MaxCatalogObjects, cancellation);
            ReplaceApplicationBlob(host, native, blob, changed, "designer.bounds", options, cancellation);
        }

        internal void EditDesigner(AccessDesigner host, string? controlName, AccessColumn? field,
            string text, CancellationToken cancellation) {
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 or AccessFormatProfile.Ace14))
                throw new NotSupportedException("Designer edits require a Jet 4 or ACE 12 or 14 application.");
            AccessDesign.ValidateCaption(text);
            if (field != null) {
                field.EnsureAttached();
                if (field.Document != this || !Tables.Contains(field.Table) || field.Table.IsLinked ||
                    !StringComparer.OrdinalIgnoreCase.Equals(field.Table.Name, host.Definition?.RecordSource) ||
                    field.Name.StartsWith("=", StringComparison.Ordinal) ||
                    field.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.ShortText))
                    throw new ArgumentException("Choose a local integer or Short Text field in the bound table.", nameof(field));
            }
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form or report.");
            EditDesignerString(host, native, controlName, (ushort)(field == null ? 17 : 27), text,
                field == null ? "designer.caption" : "designer.bind", new OfficeVbaWriteOptions(), cancellation);
        }

        private void EditDesignerString(AccessDesigner host, AccessNativeDatabase native, string? controlName,
            ushort code, string? expression, string operation, OfficeVbaWriteOptions options, CancellationToken cancellation, byte[]? clickMacro = null) {
            ValidateNativeApplicationMutation(options);
            byte[] blob = native.GetApplicationBlob(host);
            byte[] changed = AccessNativeDesigner.ReplaceString(blob, controlName, code, expression,
                native.MaxCatalogObjects, native.MaxMetadataBytes, cancellation, clickMacro);
            ReplaceApplicationBlob(host, native, blob, changed, operation, options, cancellation);
        }

        private void ReplaceApplicationBlob(AccessApplicationObject host, AccessNativeDatabase native, byte[] blob,
            byte[] changed, string operation, OfficeVbaWriteOptions options, CancellationToken cancellation) {
            if (blob.SequenceEqual(changed)) return;
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.BuildApplicationStreamReplacement(new Dictionary<string, byte[]> { [host.StoragePath + "Blob"] = changed }, maximumBytes, cancellation);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, cancellation, operation);
        }
    }
}

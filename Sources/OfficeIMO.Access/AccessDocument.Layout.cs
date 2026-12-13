using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void EditLayout(AccessDesigner host, Action<AccessDesign> edit, CancellationToken cancellation) {
            if (edit == null) throw new ArgumentNullException(nameof(edit));
            EnsureMutationAllowed();
            cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            ValidateSourceIdentity(cancellation);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native application.");
            var layout = ValidateLayoutReferences(host, native, cancellation, out _)
                ?? throw new InvalidOperationException("The designer is detached.");
            bool report = Reports.Contains(host);
            bool compact = Profile == AccessFormatProfile.Jet4;
            void ApplyEdit() {
                _readingEdits = true;
                try { edit(layout); }
                finally { _readingEdits = false; }
                EnsureMutationAllowed();
                cancellation.ThrowIfCancellationRequested();
                ValidateSourceIdentity(cancellation);
                if (!report && (layout.Margins != null || layout.DetailKeptTogether || layout.ReportHeaderHeight > 0 || layout.OrderField != null || layout.GroupField != null || layout.PageHeaderHeight != 0))
                    throw new ArgumentException("Page margins, detail pagination, ordering, grouping, page sections and report sections require a report.", nameof(edit));
                layout.Validate(this);
            }
            if (host.Definition is { ExtendedCompact: true } root) {
                var originalBlob = native.GetApplicationBlob(host, AccessNativeDatabase.CompactEdit.Property);
                var updated = AccessNativeDesigner.EditDesktopControls(originalBlob, root, layout, ApplyEdit,
                    native.MaxMetadataBytes, native.MaxCatalogObjects, cancellation);
                ReplaceApplicationBlob(host, native, originalBlob, updated, "designer.layout", options, cancellation);
                return;
            }
            var (state, blob, types) = RequireReproducibleLayout(host, native, layout, report, compact);
            ApplyEdit();
            // LayoutState rejects every removed event target, including controls in
            // removed sections and controls replaced under their original names.
            foreach (var name in layout.Removed) state.Remove(name);
            var changed = AccessNativeDesigner.Create(report, layout, compact, state);
            if (changed.Blob.SequenceEqual(blob) && changed.TypeInfo.SequenceEqual(types)) return;

            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes));
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = native.BuildApplicationStreamReplacement(new Dictionary<string, byte[]> {
                    [host.StoragePath + "Blob"] = changed.Blob,
                    [host.StoragePath + "TypeInfo"] = changed.TypeInfo
                }, maximumBytes, cancellation);
            ApplyNativeApplicationPlan(plan, _mutation?.ProjectBytes, null, new HashSet<string>(), maximumBytes, options.MaximumRecoveryBytes, cancellation, "designer.layout");
        }

        private static (AccessNativeDesigner.LayoutState State, byte[] Blob, byte[] Types) RequireReproducibleLayout(
            AccessDesigner host, AccessNativeDatabase native, AccessDesign layout, bool report, bool compact) {
            var blob = native.GetApplicationBlob(host);
            var types = host.Streams.Single(s => s.Path == host.StoragePath + "TypeInfo").Payload.GetBytes();
            var state = AccessNativeDesigner.RestoreIdentities(host.Definition!, layout, types);
            var original = AccessNativeDesigner.Create(report, layout, compact, state);
            if (!original.Blob.SequenceEqual(blob) || !original.TypeInfo.SequenceEqual(types))
                throw new NotSupportedException("The existing layout or control index contains unqualified records.");
            return (state, blob, types);
        }

        // A control can be referenced by an expression, an event procedure or another application object.
        // Require a complete, local reference inventory before changing the control namespace.
        private AccessDesign? ValidateLayoutReferences(AccessDesigner? host, AccessNativeDatabase native,
            CancellationToken cancellation, out OfficeVbaProject? project, OfficeVbaReadOptions? readOptions = null) {
            if (NativeDatabase is not { SelectedTables: null, DecodeApplicationObjects: true } ||
                Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) ||
                Forms.CatalogStatus != AccessCatalogStatus.Decoded || Reports.CatalogStatus != AccessCatalogStatus.Decoded ||
                Queries.CatalogStatus != AccessCatalogStatus.Decoded || Macros.CatalogStatus != AccessCatalogStatus.Decoded ||
                VbaProject.CatalogStatus != AccessCatalogStatus.Decoded ||
                DataMacros.Count != 0 || Macros.Any(m => !m.HasDefinition))
                throw new NotSupportedException("Use an inert Jet 4 or ACE 12 application without data macros or opaque macros.");
            bool hasClass = VbaProject.Modules.Count != 0 ||
                ApplicationStreams.Any(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase));
            project = hasClass ? GetVbaProject(readOptions, cancellation) : null;
            var classes = project == null ? null : native.GetVbaHostNames(project);
            if (classes != null && classes.Count != project!.Modules.Count)
                throw new NotSupportedException("Layout editing requires all modules to be bound designer classes.");
            foreach (var query in Queries) {
                cancellation.ThrowIfCancellationRequested();
                AccessNativeWriter.RequireRecordProjection(this, query);
            }
            AccessDesign? layout = null;
            foreach (var designer in Forms.Concat(Reports)) {
                cancellation.ThrowIfCancellationRequested();
                string name = designer.VbaClassName;
                var handlers = classes?.Contains(name) == true ? ReadLayoutHandlers(project!, name, cancellation) : null;
                AccessDesign current;
                if (host?.Definition is { ExtendedCompact: true } && designer.Definition is { ExtendedCompact: true }) {
                    if (!designer.CanEditCompactProperties || designer.CompactHasModule != (handlers != null))
                        throw new NotSupportedException("The compact designer requires a complete class and binding inventory.");
                    if (handlers != null) AccessDesignReader.ValidateCompactHandlers(designer, handlers);
                    current = AccessNativeDesigner.ReadDesktopLayout(designer);
                } else {
                    current = AccessDesignReader.ReadForEditing(designer, handlers);
                }
                if (handlers != null && handlers.Count != 0)
                    throw new NotSupportedException("Each event procedure must match a designer or control binding.");
                if (designer == host) layout = current;
            }
            return layout;
        }

        internal HashSet<string>? ReadPreviewHandlers(AccessDesigner host, CancellationToken cancellation) {
            if (host.Definition == null || !host.Definition.DescendantsAndSelf().Any(node =>
                node.EventBindings.Any(e => e.Expression.Equals("[Event Procedure]", StringComparison.OrdinalIgnoreCase))))
                return null;
            var native = _mutation?.ReadProjection ?? NativeDatabase ?? throw new NotSupportedException("Load a native form.");
            var project = GetVbaProject(cancellationToken: cancellation);
            if (!native.GetVbaHostNames(project).Contains(host.VbaClassName))
                throw new NotSupportedException("The designer has no matching document class.");
            return ReadLayoutHandlers(project, host.VbaClassName, cancellation);
        }

        // Only accept the shared writer's exact class prologue and reference-free handlers.
        // Never infer that arbitrary VBA is free of dynamic control references.
        private static HashSet<string> ReadLayoutHandlers(OfficeVbaProject project, string name, CancellationToken cancellation) {
            var declarations = ReadHandlerDeclarations(project, name, cancellation);
            if (declarations.Count == 0) throw new NotSupportedException("A complete bound event procedure is required.");
            return new HashSet<string>(declarations.Values, StringComparer.OrdinalIgnoreCase);
        }

        private static Dictionary<string, string> ReadHandlerDeclarations(OfficeVbaProject project, string name, CancellationToken cancellation) {
            var module = project.GetModule(name);
            var expected = OfficeVbaProject.Create("Database", project.CodePage)
                .AddDocumentModuleWithIdentity(name, "", OfficeVbaText.GetBaseIdentity(module.Source)!, documentClass: true);
            var handlers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            const string prefix = "Private Sub ";
            string? declaration = null;
            bool assigned = false, compareDatabase = false, explicitNames = false;
            if (!module.Source.StartsWith(expected.Source, StringComparison.Ordinal)) {
                // A design save in Access 16 moves these two attributes to the
                // end of the header in reverse order. Require the exact values.
                const string customizable = "Attribute VB_Customizable = True\r\n";
                const string derived = "Attribute VB_TemplateDerived = False\r\n";
                string desktop = expected.Source.Replace(customizable + derived, "") + derived + customizable;
                if (desktop.Length != expected.Source.Length || !module.Source.StartsWith(desktop, StringComparison.Ordinal))
                    throw new NotSupportedException("Unqualified designer class attributes.");
            }
            using var reader = new StringReader(module.Source.Substring(expected.Source.Length));
            while (reader.ReadLine() is string line) {
                cancellation.ThrowIfCancellationRequested();
                // No accepted statement contains a string literal. An apostrophe
                // can only start a comment after a complete supported statement.
                int comment = line.IndexOf('\'');
                line = (comment < 0 ? line : line.Substring(0, comment)).Trim();
                if (line.Length == 0) continue;
                if (handlers.Count == 0) {
                    if (!compareDatabase && line.Equals("Option Compare Database", StringComparison.OrdinalIgnoreCase)) {
                        compareDatabase = true;
                        continue;
                    }
                    if (!explicitNames && line.Equals("Option Explicit", StringComparison.OrdinalIgnoreCase)) {
                        explicitNames = true;
                        continue;
                    }
                }
                if (declaration != null) {
                    if (line.Equals("End Sub", StringComparison.OrdinalIgnoreCase)) {
                        declaration = null;
                    } else if (!assigned && IsLiteralEventAssignment(declaration, line)) {
                        assigned = true;
                    } else {
                        throw new NotSupportedException("Unsupported event procedure body for layout editing.");
                    }
                    continue;
                }
                if (!line.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
                    !line.EndsWith(")", StringComparison.Ordinal))
                    throw new NotSupportedException("Expected a private event procedure for layout editing.");
                // Match the entire declaration, including argument names and types, to
                // one supported binding. Unmatched declarations block the edit.
                declaration = line.Substring(prefix.Length);
                assigned = false;
                int open = declaration.IndexOf('(');
                string procedureName = open > 0 ? declaration.Substring(0, open).Trim() : "";
                if (procedureName.Length == 0 || handlers.ContainsKey(procedureName))
                    throw new NotSupportedException("Invalid or duplicate event procedure name.");
                declaration = NormalizeHandlerArguments(declaration, open);
                handlers.Add(procedureName, declaration);
            }
            if (declaration != null)
                throw new NotSupportedException("A complete bound event procedure is required.");
            return handlers;
        }

        // The qualified Access event parameters are all references. VBA permits
        // spelling out ByRef on individual arguments. Normalize for comparison only,
        // never the module source. Preserve unknown syntax as a signature mismatch.
        private static string NormalizeHandlerArguments(string declaration, int open) {
            if (declaration.Length > 512 || open == declaration.Length - 2) return declaration;
            var arguments = declaration.Substring(open + 1, declaration.Length - open - 2).Split(',');
            if (arguments.Length > 4) return declaration;
            var spacing = new[] { ' ', '\t' };
            for (int i = 0; i < arguments.Length; i++) {
                string[] words = arguments[i].Split(spacing, StringSplitOptions.RemoveEmptyEntries);
                int start = words.Length == 4 && words[0].Equals("ByRef", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
                if (words.Length != start + 3 || !words[start + 1].Equals("As", StringComparison.OrdinalIgnoreCase))
                    return declaration;
                arguments[i] = words[start] + " As " + words[start + 2];
            }
            return declaration.Substring(0, open + 1) + string.Join(", ", arguments) + ")";
        }

        // Only a literal write to a supported argument of this handler can qualify.
        // The binding check separately verifies the full declaration and receiver.
        private static bool IsLiteralEventAssignment(string declaration, string line) {
            int open = declaration.IndexOf('(');
            int equals = line.IndexOf('=');
            if (open < 1 || equals < 1) return false;
            int end = declaration.IndexOf(',', open);
            if (end < 0) end = declaration.Length - 1;
            string parameter = declaration.Substring(open + 1, end - open - 1);
            string target = line.Substring(0, equals).TrimEnd();
            string value = line.Substring(equals + 1).TrimStart();
            if (target.Equals("Response", StringComparison.OrdinalIgnoreCase))
                return declaration.EndsWith("_Error(DataErr As Integer, Response As Integer)", StringComparison.OrdinalIgnoreCase)
                    && value is "0" or "1";
            if (!parameter.Equals(target + " As Integer", StringComparison.OrdinalIgnoreCase)) return false;
            if (target.Equals("Cancel", StringComparison.OrdinalIgnoreCase))
                return value is "0" or "-1" || value.Equals("True", StringComparison.OrdinalIgnoreCase) ||
                    value.Equals("False", StringComparison.OrdinalIgnoreCase);
            return value == "0" && (target.Equals("KeyCode", StringComparison.OrdinalIgnoreCase) ||
                target.Equals("KeyAscii", StringComparison.OrdinalIgnoreCase));
        }
    }
}

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private IReadOnlyList<AccessDiagnostic> AssessDesignerEvents(CancellationToken cancellation) {
            var issues = new List<AccessDiagnostic>();
            if (NativeDatabase is not { DecodeApplicationObjects: true, SelectedTables: null } ||
                Forms.CatalogStatus != AccessCatalogStatus.Decoded || Reports.CatalogStatus != AccessCatalogStatus.Decoded ||
                Macros.CatalogStatus != AccessCatalogStatus.Decoded) {
                issues.Add(new AccessDiagnostic("access.events.incomplete-catalog",
                    "Load the full database with application decoding enabled to check designer events.", Id));
                return issues.AsReadOnly();
            }
            var classes = ReadAuditHandlers(cancellation);
            foreach (var host in Forms.Concat(Reports)) {
                cancellation.ThrowIfCancellationRequested();
                if (host.HasPendingDelta || host.Definition == null) {
                    issues.Add(new AccessDiagnostic("access.events.unverified-designer",
                        "The designer is opaque or has incremental changes. Its events cannot be verified.", host.Id));
                    continue;
                }
                var handlers = classes.TryGetValue(host, out var declarations)
                    ? new HashSet<string>(declarations.Values, StringComparer.OrdinalIgnoreCase) : null;
                try {
                    foreach (var node in host.Definition.DescendantsAndSelf()) {
                        cancellation.ThrowIfCancellationRequested();
                        AccessDesignReader.ValidateStoredEvents(host, node, handlers);
                    }
                } catch (Exception ex) when (ex is NotSupportedException or ArgumentException) {
                    issues.Add(new AccessDiagnostic("access.events.unresolved",
                        "A designer event has an unverified target or inconsistent native records. Inspect its bindings with AccessAudit.", host.Id));
                }
            }
            return issues.AsReadOnly();
        }

        // Read a detached project at most once per inspection. An unsupported class
        // cannot establish a missing procedure, even if a text search finds no match.
        internal Dictionary<AccessDesigner, Dictionary<string, string>> ReadAuditHandlers(CancellationToken cancellation) {
            var result = new Dictionary<AccessDesigner, Dictionary<string, string>>();
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (native == null || VbaProject.CatalogStatus != AccessCatalogStatus.Decoded ||
                VbaProject.Modules.Count == 0 || VbaProject.Modules.Any(module => module.Source == null)) return result;
            OfficeVbaProject? project = null;
            HashSet<string>? classes = null;
            foreach (var host in Forms.Concat(Reports)) {
                cancellation.ThrowIfCancellationRequested();
                if (host.HasPendingDelta || host.Definition == null || !host.Definition.DescendantsAndSelf().Any(node =>
                    node.EventBindings.Any(e => e.Expression.Equals("[Event Procedure]", StringComparison.OrdinalIgnoreCase)))) continue;
                try {
                    project ??= GetVbaProject(cancellationToken: cancellation);
                    classes ??= native.GetVbaHostNames(project);
                    if (classes.Contains(host.VbaClassName))
                        result.Add(host, ReadHandlerDeclarations(project, host.VbaClassName, cancellation));
                } catch (Exception ex) when (ex is NotSupportedException or InvalidDataException or ArgumentException or FormatException) {
                    // Unsupported project metadata affects every host. An unfamiliar
                    // handler body affects only the class being inspected.
                    if (classes == null) break;
                }
            }
            return result;
        }
    }
}

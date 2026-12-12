using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private void ApplyNativeApplicationPlan(AccessNativeWriter plan, byte[]? projectBytes, OfficeVbaProject? project, ISet<string> hosts, long maximumBytes, CancellationToken cancellationToken, string operation, string? addedMacro = null) {
            using var candidate = OpenCandidate(plan, maximumBytes, cancellationToken);
            if (project != null) {
                if (candidate.VbaProject.CatalogStatus != AccessCatalogStatus.Decoded || candidate.VbaProject.Modules.Count != project.Modules.Count)
                    throw new InvalidDataException("The native candidate did not retain its complete VBA inventory.");
                string[] ordinary = project.Modules.Where(x => !hosts.Contains(x.Name)).Select(x => x.Name).OrderBy(x => x, StringComparer.OrdinalIgnoreCase).ToArray();
                if (!ordinary.SequenceEqual(candidate.Catalog.Where(x => x.NativeType == -32761).Select(x => x.Name).OrderBy(x => x, StringComparer.OrdinalIgnoreCase), StringComparer.OrdinalIgnoreCase))
                    throw new InvalidDataException("The native ordinary-module catalog and VBA inventory disagree.");
            } else {
                AccessStorageStream[] before = ApplicationStreams.Where(x => x.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase)).ToArray();
                AccessStorageStream[] after = candidate.ApplicationStreams.Where(x => x.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase)).ToArray();
                if (before.Length != after.Length || before.Any(x => !after.Any(y => x.Path.Equals(y.Path, StringComparison.OrdinalIgnoreCase)
                    && x.Payload.GetBytes().SequenceEqual(y.Payload.GetBytes()))))
                    throw new InvalidDataException("A designer-only edit changed its unrelated VBA storage.");
            }
            NativeMutation? previous = _mutation; AccessVbaProjectInfo previousInfo = VbaProject;
            IReadOnlyList<AccessStorageStream> previousStreams = ApplicationStreams;
            AccessCatalogEntry[] previousCatalog = Catalog.Items.ToArray();
            AccessCatalogEntry[] nextModules = candidate.Catalog.Where(x => x.NativeType == -32761).Select(entry => {
                AccessCatalogEntry? retained = previousCatalog.FirstOrDefault(x => x.NativeType == -32761 && x.NativeId == entry.NativeId);
                if (retained?.Name == entry.Name) return retained;
                return new AccessCatalogEntry(this, entry.Name, entry.NativeType, entry.Flags, retained?.Id) {
                    NativeId = entry.NativeId, NativeParentId = entry.NativeParentId, NativeRecord = entry.NativeRecord,
                    Owner = entry.Owner, NativePayloads = entry.NativePayloads, Diagnostics = entry.Diagnostics
                };
            }).ToArray();
            AccessApplicationObject? created = null;
            if (addedMacro != null) {
                var macro = candidate.Macros[addedMacro];
                if (macro.ActionMacro == null || candidate.Macros.Count != Macros.Count + 1)
                    throw new InvalidDataException("The native candidate did not retain the new macro definition.");
                var entry = macro.CatalogEntry;
                var catalog = new AccessCatalogEntry(this, entry.Name, entry.NativeType, entry.Flags) {
                    NativeId = entry.NativeId, NativeParentId = entry.NativeParentId, NativeRecord = entry.NativeRecord,
                    Owner = entry.Owner, NativePayloads = entry.NativePayloads, Diagnostics = entry.Diagnostics
                };
                created = new AccessApplicationObject(this, macro.Name, catalog, macro.StoragePath) {
                    ActionMacro = macro.ActionMacro, Streams = macro.Streams
                };
                created.Diagnostics = Array.AsReadOnly(macro.Diagnostics.Select(x => new AccessDiagnostic(x.Code, x.Message, created.Id)).ToArray());
            }
            var hostRefresh = PrepareVbaHostRefresh(candidate);
            cancellationToken.ThrowIfCancellationRequested();
            NativeMutation next = BindCandidate(candidate, plan, projectBytes);
            Action? undoBindings = project == null ? null : BindVbaModuleIdentities(project, nextModules, HasActiveUpdate);
            var previousDependencies = Dependencies;
            hostRefresh.Apply();
            if (operation == "designer.bind") {
                try { next.ReadProjection.LoadDependencies(); }
                catch {
                    hostRefresh.Undo();
                    Dependencies = previousDependencies;
                    next.ReadProjection.Dispose();
                    throw;
                }
            }
            if (HasActiveUpdate && previous != null) _undoSnapshots.Add(previous);
            _mutation = next; VbaProject = candidate.VbaProject; ApplicationStreams = candidate.ApplicationStreams;
            Catalog.Items.RemoveAll(x => x.NativeType == -32761); Catalog.Items.AddRange(nextModules);
            if (created != null) {
                Catalog.Items.Add(created.CatalogEntry);
                Macros.Items.Add(created);
            }
            Changed(() => {
                if (created != null) {
                    Macros.Items.Remove(created);
                    created.Attached = created.CatalogEntry.Attached = false;
                }
                _mutation = previous; VbaProject = previousInfo; ApplicationStreams = previousStreams;
                Catalog.Items.Clear(); Catalog.Items.AddRange(previousCatalog);
                hostRefresh.Undo();
                Dependencies = previousDependencies;
                undoBindings?.Invoke();
                if (previous != null) _undoSnapshots.Remove(previous);
                next.ReadProjection.Dispose();
            }, operation: operation);
        }

    }
}

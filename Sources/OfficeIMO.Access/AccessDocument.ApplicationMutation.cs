using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private void ApplyNativeApplicationPlan(AccessNativeWriter plan, byte[]? projectBytes, OfficeVbaProject? project, ISet<string> hosts, long maximumBytes, long recoveryLimit, CancellationToken cancellationToken, string operation, string? addedName = null, short addedType = 0, AccessApplicationObject? removed = null, string? resizedReport = null) {
            CheckRecoveryBudget(recoveryLimit, checked(2 * plan.Length + (projectBytes?.Length ?? 0)));
            using var candidate = OpenCandidate(plan, maximumBytes, cancellationToken);
            // The reader preserves over-limit designers as opaque. An edit must
            // never turn a previously decoded designer into an opaque object.
            foreach (var host in Forms.Concat(Reports)) {
                if (host == removed || !host.HasDefinition) continue;
                var saved = host.CatalogEntry.NativeType == -32768 ? candidate.Forms[host.Name] : candidate.Reports[host.Name];
                if (!saved.HasDefinition)
                    throw new InvalidDataException($"The edited designer '{host.Name}' exceeds the reader limits or cannot be decoded.");
            }
            if (resizedReport != null) {
                var report = candidate.Reports[resizedReport];
                report.PrepareReport(cancellationToken: cancellationToken).MeasurePage(report.ReadPageSettings());
            }
            if (addedType == -32766 && Profile == AccessFormatProfile.Ace14)
                ValidateScriptAppend(candidate);
            if (project != null) {
                if (candidate.VbaProject.CatalogStatus != AccessCatalogStatus.Decoded || candidate.VbaProject.Modules.Count != project.Modules.Count)
                    throw new InvalidDataException("The native candidate did not retain its complete VBA inventory.");
                if (removed is AccessDesigner) {
                    var surviving = candidate.VbaProject.Modules.ToDictionary(m => m.Name, StringComparer.OrdinalIgnoreCase);
                    if (project.Modules.Any(m => !surviving.TryGetValue(m.Name, out var saved) || saved.Source != m.Source))
                        throw new InvalidDataException("A surviving designer class changed during removal.");
                }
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
            Action? applyCollectionChange = null, undoCollectionChange = null;
            void PrepareAddition<T>(AccessObjectCollection<T> current, AccessObjectCollection<T> updated,
                Func<T, AccessCatalogEntry, T> create) where T : AccessApplicationObject {
                var added = updated[addedName!];
                if (updated.Count != current.Count + 1 || !added.HasDefinition)
                    throw new InvalidDataException("The native candidate did not retain the new application definition.");
                var entry = added.CatalogEntry;
                var catalog = new AccessCatalogEntry(this, entry.Name, entry.NativeType, entry.Flags) {
                    NativeId = entry.NativeId, NativeParentId = entry.NativeParentId, NativeRecord = entry.NativeRecord,
                    Owner = entry.Owner, NativePayloads = entry.NativePayloads, Diagnostics = entry.Diagnostics
                };
                T item = create(added, catalog);
                item.Streams = added.Streams;
                item.Diagnostics = Array.AsReadOnly(added.Diagnostics.Select(x => new AccessDiagnostic(x.Code, x.Message, item.Id)).ToArray());
                created = item;
                applyCollectionChange = () => {
                    current.Items.Add(item);
                    if (item is AccessMacro) Macros.InvalidateBindings();
                };
                undoCollectionChange = () => {
                    current.Items.Remove(item);
                    if (item is AccessMacro) Macros.InvalidateBindings();
                };
            }
            if (addedName != null) {
                if (addedType == -32766)
                    PrepareAddition(Macros, candidate.Macros, (added, entry) =>
                        new AccessMacro(this, entry, added.StoragePath) { Definition = added.Definition });
                else if (addedType is -32768 or -32764)
                    PrepareAddition(addedType == -32768 ? Forms : Reports, addedType == -32768 ? candidate.Forms : candidate.Reports,
                        (added, entry) => new AccessDesigner(this, entry, added.StoragePath) { Definition = added.Definition });
                else throw new InvalidDataException("Unknown application object type.");
            }
            void PrepareRemoval<T>(AccessObjectCollection<T> current, AccessObjectCollection<T> updated, T target)
                where T : AccessApplicationObject {
                int index = current.Items.IndexOf(target);
                if (index < 0 || updated.Count != current.Count - 1 ||
                    candidate.Catalog.Any(e => e.NativeId == target.CatalogEntry.NativeId) ||
                    candidate.ApplicationStreams.Any(s => s.Path.StartsWith(target.StoragePath!, StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidDataException("The native candidate did not remove the selected application object.");
                applyCollectionChange = () => {
                    current.Items.RemoveAt(index);
                    target.Attached = target.CatalogEntry.Attached = false;
                    if (target is AccessMacro) Macros.InvalidateBindings();
                };
                undoCollectionChange = () => {
                    current.Items.Insert(index, target);
                    target.Attached = target.CatalogEntry.Attached = true;
                    if (target is AccessMacro) Macros.InvalidateBindings();
                };
            }
            if (removed is AccessMacro macro) PrepareRemoval(Macros, candidate.Macros, macro);
            if (removed is AccessDesigner designer) {
                if (Reports.Contains(designer)) PrepareRemoval(Reports, candidate.Reports, designer);
                else PrepareRemoval(Forms, candidate.Forms, designer);
            }
            var hostRefresh = PrepareVbaHostRefresh(candidate, removed);
            cancellationToken.ThrowIfCancellationRequested();
            NativeMutation next = BindCandidate(candidate, plan, projectBytes);
            Action? undoBindings = project == null ? null : BindVbaModuleIdentities(project, nextModules, HasActiveUpdate);
            var previousDependencies = Dependencies;
            hostRefresh.Apply();
            applyCollectionChange?.Invoke();
            if (operation is "designer.combo-source" or "designer.bind" or "designer.expression" or "designer.layout" or "event.set" or "event.macro" ||
                created is AccessDesigner or AccessMacro || removed != null) {
                try { next.ReadProjection.LoadDependencies(); }
                catch {
                    undoCollectionChange?.Invoke();
                    hostRefresh.Undo();
                    Dependencies = previousDependencies;
                    next.ReadProjection.Dispose();
                    throw;
                }
            }
            if (HasActiveUpdate && previous != null) _undoSnapshots.Add(previous);
            _mutation = next; VbaProject = candidate.VbaProject; ApplicationStreams = candidate.ApplicationStreams;
            Catalog.Items.RemoveAll(x => x.NativeType == -32761); Catalog.Items.AddRange(nextModules);
            if (created != null) Catalog.Items.Add(created.CatalogEntry);
            if (removed != null) Catalog.Items.Remove(removed.CatalogEntry);
            Changed(() => {
                undoCollectionChange?.Invoke();
                if (created != null) {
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

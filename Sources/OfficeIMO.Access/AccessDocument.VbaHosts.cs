namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void SetCodeBehind(AccessDesigner host, string source, OfficeVbaWriteOptions? options, CancellationToken cancellation) {
            ArgumentNullException.ThrowIfNull(source);
            EnsureMutationAllowed(); cancellation.ThrowIfCancellationRequested();
            ValidateVbaHost(host);
            AccessNativeDatabase native = _mutation?.ReadProjection ?? NativeDatabase
                ?? throw new NotSupportedException("Code-behind requires an existing native application.");
            options ??= new OfficeVbaWriteOptions(); ValidateNativeApplicationMutation(options);
            byte[] properties = native.GetVbaHostProperties(host);
            int moduleOffset = AccessNativeDatabase.HostModuleValueOffset(properties);
            string name = host.VbaClassName;
            OfficeVbaProject project = ApplicationStreams.Any(x => x.Path.StartsWith("VBA/VBAProject/", StringComparison.OrdinalIgnoreCase))
                ? GetVbaProject(new OfficeVbaReadOptions { MaximumProjectBytes = options.MaximumProjectBytes, MaximumExpandedBytes = options.MaximumExpandedBytes }, cancellation)
                : OfficeVbaProject.Create("Database");
            if (properties[moduleOffset] == 1) {
                native.GetVbaHostNames(project);
                project.SetModuleSource(name, source);
                SetVbaProjectCore(project, options, cancellation, null, null);
                return;
            }
            if (project.Modules.Any(x => x.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("The form/report name already has an unbound VBA module.");
            project.AddDocumentModuleWithIdentity(name, source, "0" + Guid.NewGuid().ToString("B").ToUpperInvariant(), documentClass: true);
            properties[moduleOffset] = 1;
            SetVbaProjectCore(project, options, cancellation, new HashSet<string>(StringComparer.OrdinalIgnoreCase) { name },
                new Dictionary<string, byte[]> { [host.StoragePath + "PropData"] = properties });
        }

        private void ValidateVbaHost(AccessDesigner host) {
            host.EnsureAttached();
            if (host.Document != this || !Forms.Concat(Reports).Contains(host) || host.StoragePath == null)
                throw new NotSupportedException("Only qualified existing native forms and reports accept code-behind or event edits.");
        }

        private (Action Apply, Action Undo) PrepareVbaHostRefresh(AccessDocument candidate, AccessApplicationObject? removed) {
            var changes = new List<(Action Apply, Action Undo)>();
            void Prepare<T, TDefinition>(IEnumerable<T> current, IEnumerable<T> updated,
                Func<T, TDefinition> read, Action<T, TDefinition> assign) where T : AccessApplicationObject {
                var byId = updated.ToDictionary(x => x.CatalogEntry.NativeId);
                foreach (var host in current) {
                    if (ReferenceEquals(host, removed)) continue;
                    if (!byId.TryGetValue(host.CatalogEntry.NativeId, out var next))
                        throw new InvalidDataException("The native candidate did not retain an application catalog identity.");
                    var streams = host.Streams;
                    var definition = read(host);
                    var diagnostics = host.Diagnostics;
                    var nextDiagnostics = Array.AsReadOnly(next.Diagnostics.Select(x => new AccessDiagnostic(x.Code, x.Message, host.Id)).ToArray());
                    changes.Add((() => {
                        host.Streams = next.Streams;
                        assign(host, read(next));
                        host.Diagnostics = nextDiagnostics;
                    }, () => {
                        host.Streams = streams;
                        assign(host, definition);
                        host.Diagnostics = diagnostics;
                    }));
                }
            }
            Prepare(Forms, candidate.Forms, x => (x.Definition, x.UnresolvedFeatures),
                (x, value) => (x.Definition, x.UnresolvedFeatures) = value);
            Prepare(Reports, candidate.Reports, x => (x.Definition, x.UnresolvedFeatures),
                (x, value) => (x.Definition, x.UnresolvedFeatures) = value);
            Prepare(Macros, candidate.Macros, x => x.Definition, (x, value) => x.Definition = value);
            return (() => changes.ForEach(change => change.Apply()), () => changes.ForEach(change => change.Undo()));
        }
    }
}

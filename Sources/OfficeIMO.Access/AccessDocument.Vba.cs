using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        /// <summary>Loads a detached editable VBA project from the decoded native application storage.</summary>
        /// <remarks>Editing the returned project does not change this database. Missing or opaque source is rejected by the shared project editor; inspection remains available through <see cref="VbaProject"/>.</remarks>
        public OfficeVbaProject GetVbaProject(OfficeVbaReadOptions? options = null, CancellationToken cancellationToken = default) {
            EnsureNotDisposed(); cancellationToken.ThrowIfCancellationRequested();
            if (VbaProject.CatalogStatus != AccessCatalogStatus.Decoded)
                throw new NotSupportedException("The Access VBA project is not decoded. Its native storage remains preserve-only.");
            options ??= new OfficeVbaReadOptions();
            if (options.MaxProjectBytes < 1 || options.MaxExpandedBytes < 1) throw new ArgumentOutOfRangeException(nameof(options));
            OfficeVbaProject project = OfficeVbaProject.Load(_mutation?.ProjectBytes ?? (_mutation?.ReadProjection ?? NativeDatabase!).DetachVbaProject(options.MaxProjectBytes, cancellationToken), options);
            BindVbaModuleIdentities(project, Catalog.Items, undoable: false);
            return project;
        }

        /// <summary>Stages a shared VBA project in a qualified native MDB/ACCDB snapshot. Call Save to persist it.</summary>
        /// <remarks>Native table schemas and unrelated application objects remain unchanged. No VBA is executed or compiled. Storage, host metadata and permission layouts outside the qualified boundary are rejected before document mutation.</remarks>
        public void SetVbaProject(OfficeVbaProject project, OfficeVbaEditOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(project);
            WithApplicationStorage(target => { target.SetVbaProjectCore(project, options, cancellationToken, null, null); return true; }, cancellationToken);
        }

        private void SetVbaProjectCore(OfficeVbaProject project, OfficeVbaEditOptions? options, CancellationToken cancellationToken,
            ISet<string>? addedHosts, IReadOnlyDictionary<string, byte[]>? hostStreams) {
            ArgumentNullException.ThrowIfNull(project);
            EnsureMutationAllowed(); cancellationToken.ThrowIfCancellationRequested();
            if (NativeDatabase == null || CatalogStatus != AccessCatalogStatus.Decoded || VbaProject.CatalogStatus != AccessCatalogStatus.Decoded)
                throw new NotSupportedException("VBA application requires a decoded native database and project.");
            ValidateSourceIdentity(cancellationToken);
            AccessNativeDatabase source = _mutation?.ReadProjection ?? NativeDatabase;
            IReadOnlyDictionary<OfficeVbaModule, string> appliedNames = ResolveVbaModuleNames(project);
            options ??= new OfficeVbaEditOptions();
            var (bytes, compound) = WriteVbaProject(project, options, cancellationToken);
            const string prefix = "VBA/VBAProject/";
            AccessStorageStream[] original = ApplicationStreams.Where(x => x.Path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (project.Modules.All(module => VbaModuleSourceName(module, appliedNames) != null)
                && original.Length == compound.Streams.Count && original.All(x => compound.Streams.TryGetValue(x.Path.Substring(prefix.Length), out byte[]? value) && x.Payload.GetBytes().SequenceEqual(value))
                && (hostStreams == null || hostStreams.All(x => source.ApplicationStreamEquals(x.Key, x.Value)))) {
                // Acceptance records the visible identities even when no native bytes change,
                // just as GetVbaProject does. Identities discarded by rollback remain stale.
                BindVbaModuleIdentities(project, Catalog.Items, undoable: false);
                return;
            }
            OfficeVbaProject current = original.Length == 0 ? OfficeVbaProject.Create(project.Name, project.CodePage)
                : GetVbaProject(new OfficeVbaReadOptions { MaxProjectBytes = options.MaxProjectBytes, MaxExpandedBytes = options.MaxExpandedBytes }, cancellationToken);
            if (current.IsProtected || project.IsProtected) throw new InvalidOperationException("Access VBA editing does not bypass project protection.");
            HashSet<string> hosts = source.GetVbaHostNames(current);
            if (addedHosts != null) hosts.UnionWith(addedHosts);
            ValidateAccessVbaHostModules(current, project, hosts, appliedNames, addedHosts);
            foreach (AccessDesigner host in Forms.Concat(Reports)) {
                string name = (host.CatalogEntry.NativeType == -32768 ? "Form_" : "Report_") + host.Name;
                if (!hosts.Contains(name) && project.Modules.Any(x => x.Kind == OfficeVbaModuleKind.Document && x.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                    throw new NotSupportedException("Adding new form/report code-behind requires qualified host metadata authoring.");
            }
            ValidateNativeApplicationMutation(options);
            long maximumBytes = Math.Min(int.MaxValue, checked(Math.Max(_inputLimit, source.Snapshot().Length) + options.MaxProjectBytes));
            AccessNativeWriter plan;
            using (source.PreserveMutationMetadataAllowance())
                plan = source.BuildVbaMutation(project, compound, maximumBytes, cancellationToken, hosts, appliedNames, hostStreams);
            ApplyNativeApplicationPlan(plan, bytes, project, hosts, maximumBytes, options.MaxRecoveryBytes, cancellationToken, "vba.apply");
        }

        private static (byte[] Bytes, OfficeCompoundFile Compound) WriteVbaProject(OfficeVbaProject project,
            OfficeVbaEditOptions options, CancellationToken cancellationToken) {
            byte[] bytes = project.Write(options).GetBytes();
            var limits = new OfficeCompoundReadOptions(maxStreamBytes: options.MaxProjectBytes, maxTotalStreamBytes: options.MaxProjectBytes);
            if (!OfficeCompoundFileReader.TryRead(bytes, limits, cancellationToken, out OfficeCompoundFile? compound, out string? error) || compound == null)
                throw new InvalidDataException(error ?? "The VBA writer did not produce a valid project.");
            return (bytes, compound);
        }

        private static void ValidateAccessVbaHostModules(OfficeVbaProject original, OfficeVbaProject replacement, ISet<string> boundHosts,
            IReadOnlyDictionary<OfficeVbaModule, string>? appliedNames, ISet<string>? addedHosts) {
            foreach (OfficeVbaModule module in replacement.Modules) {
                string? identity = VbaModuleSourceName(module, appliedNames);
                OfficeVbaModule? previous = identity == null ? null : original.Modules.FirstOrDefault(x => x.Name.Equals(identity, StringComparison.OrdinalIgnoreCase));
                if (previous != null && previous.Kind != module.Kind) throw new ArgumentException("Replacing an Access module cannot change its native persistence kind.", nameof(replacement));
            }
            OfficeVbaModule[] hosts = original.Modules.Where(x => boundHosts.Contains(x.Name)).ToArray();
            OfficeVbaModule[] updated = replacement.Modules.Where(x => boundHosts.Contains(x.Name)).ToArray();
            if (hosts.Length + (addedHosts?.Count ?? 0) != updated.Length || hosts.Any(host => !updated.Any(x => x.Kind == host.Kind && x.Name.Equals(host.Name, StringComparison.OrdinalIgnoreCase)
                && string.Equals(OfficeVbaText.GetBaseIdentity(x.Source), OfficeVbaText.GetBaseIdentity(host.Source), StringComparison.OrdinalIgnoreCase))))
                throw new ArgumentException("Access form/report module identities must remain bound to their existing host.", nameof(replacement));
            if (replacement.Modules.Any(x => x.Kind != OfficeVbaModuleKind.Standard && x.Kind != OfficeVbaModuleKind.Class && !boundHosts.Contains(x.Name)))
                throw new NotSupportedException("Access VBA persistence supports ordinary and qualified form/report class modules.");
        }
    }
}

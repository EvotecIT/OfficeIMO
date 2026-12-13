using OfficeIMO.Core.Internal;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        private void LoadApplicationObjects(CancellationToken cancellation) {
            // Retain Jet 3 catalog identities without assuming the Jet 4 storage grammar.
            var streams = Layout.IsJet3 ? new Dictionary<string, AccessStorageStream>() : ReadApplicationStorage(cancellation);
            // Designer diagnostics resolve named event targets against the macro catalog.
            LoadApplicationCollection(_document.Macros, -32766, "Scripts", streams, cancellation,
                (entry, path) => new AccessMacro(_document, entry, path));
            LoadApplicationCollection(_document.Forms, -32768, "Forms", streams, cancellation,
                (entry, path) => new AccessDesigner(_document, entry, path));
            LoadApplicationCollection(_document.Reports, -32764, "Reports", streams, cancellation,
                (entry, path) => new AccessDesigner(_document, entry, path));
            if (Layout.IsJet3) {
                _document.VbaProject = new AccessVbaProjectInfo(AccessCatalogStatus.NotDecoded);
                return;
            }
            LoadDataMacros(cancellation);
            LoadResources(cancellation);
            LoadDependencies();
            const string prefix = "VBA/VBAProject/";
            Dictionary<string, byte[]> projectStreams = streams.Where(x => x.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                .ToDictionary(x => x.Key.Substring(prefix.Length), x => x.Value.Payload.GetBytes(), StringComparer.OrdinalIgnoreCase);
            if (projectStreams.Count == 0) {
                _document.VbaProject = new AccessVbaProjectInfo(_catalog.Any(x => x.Type == -32761) ? AccessCatalogStatus.NotDecoded : AccessCatalogStatus.Decoded);
                return;
            }
            OfficeVbaInspection inspection;
            try { inspection = OfficeVbaProjectInspector.Inspect(projectStreams, MaxMetadataBytes, cancellation); }
            catch (Exception exception) when (exception is NotSupportedException || exception is System.Text.DecoderFallbackException) {
                inspection = new OfficeVbaInspection("The project directory contains an unsupported text encoding; its native streams remain preserve-only.");
            }
            _document.VbaProject = new AccessVbaProjectInfo(inspection.Limitation == null ? AccessCatalogStatus.Decoded : AccessCatalogStatus.NotDecoded) {
                Name = inspection.Name, CodePage = inspection.CodePage,
                Modules = Array.AsReadOnly(inspection.Modules.Select(x => new AccessVbaModuleInfo(x, prefix)).ToArray()),
                References = Array.AsReadOnly(inspection.References.Select(x => new AccessVbaReferenceInfo(x)).ToArray()),
                Diagnostics = inspection.Limitation == null ? Array.AsReadOnly(Array.Empty<OfficeDiagnostic>())
                    : Array.AsReadOnly(new[] { AccessDiagnostics.Create("access.vba.directory-opaque", inspection.Limitation) })
            };
        }
        private void LoadApplicationCollection<T>(AccessObjectCollection<T> collection, int catalogType, string group,
            Dictionary<string, AccessStorageStream> streams, CancellationToken cancellation,
            Func<AccessCatalogEntry, string?, T> create) where T : AccessApplicationObject {
            Dictionary<string, int>? slots = null;
            if (streams.TryGetValue(group + "/\u0003DirData", out AccessStorageStream? directory)) {
                AccountMetadata(directory.Payload.Length);
                slots = ReadObjectDirectory(directory.Payload.GetBytes());
            }
            foreach (AccessCatalogEntry? catalog in _document.Catalog.Where(x => x.NativeType == catalogType)) {
                cancellation.ThrowIfCancellationRequested();
                string? path = slots != null && slots.TryGetValue(catalog.Name, out int slot) ? group + "/" + slot.ToString(System.Globalization.CultureInfo.InvariantCulture) + "/" : null;
                T model = create(catalog, path);
                model.Streams = path == null ? Array.AsReadOnly(Array.Empty<AccessStorageStream>())
                        : Array.AsReadOnly(streams.Where(x => x.Key.StartsWith(path, StringComparison.OrdinalIgnoreCase)).Select(x => x.Value).ToArray());
                if (path != null && streams.TryGetValue(path + "Blob", out AccessStorageStream? blob)) {
                    AccountMetadata(blob.Payload.Length);
                    byte[] payload = blob.Payload.GetBytes();
                    if (model is AccessMacro macro) macro.Definition = AccessNativeActionMacro.Read(payload);
                    else if (model is AccessDesigner designer) {
                        var definition = AccessNativeDesigner.Read(payload, MaxCatalogObjects, cancellation);
                        if (definition is { ExtendedCompact: true } && designer.HasPendingDelta) {
                            var changes = designer.Streams.Where(AccessDesigner.IsDesignerDelta).ToArray();
                            if (changes.Length == 1 && changes[0].Path == path + "BlobDelta") {
                                AccountMetadata(changes[0].Payload.Length);
                                designer.Definition = AccessNativeDesigner.ReadAdditiveDelta(definition,
                                    changes[0].Payload.GetBytes(), MaxCatalogObjects, cancellation, out var unresolved);
                                designer.UnresolvedFeatures = unresolved;
                            }
                            if (designer.Definition == null)
                                designer.UnresolvedFeatures |= AccessNativeDesigner.InspectFeatures(definition, cancellation);
                        } else {
                            designer.Definition = definition;
                        }
                    }
                }
                var diagnostic = model switch {
                    AccessMacro { HasDefinition: true } => AccessDiagnostics.Create("access.application.action-macro-inert",
                        "Argument-free actions are read without execution. Other layouts remain preserve-only.", model.Id),
                    AccessDesigner { CanEditAdditiveBaseProperties: true } => AccessDiagnostics.Create(
                        "access.application.compact-captions",
                        "Explicit host and label captions and qualified report print settings can change. Static report dimensions must fit the saved page. Label moves update the corresponding cached edges in the additive designer.", model.Id),
                    AccessDesigner { CanEditCompactProperties: true } => AccessDiagnostics.Create(
                        "access.application.compact-properties",
                        "This compact layout supports inert events. Caption and dimension edits validate any attached class and its event procedures first.", model.Id),
                    AccessDesigner { CanEditCompactEvents: true } => AccessDiagnostics.Create(
                        "access.application.compact-events",
                        "Compact layouts with a class module or existing event bindings allow event edits after host validation.", model.Id),
                    AccessDesigner { Definition: { ExtendedCompact: true } layout } => AccessDiagnostics.Create(
                        "access.application.compact-inspection",
                        layout.IncludesDelta
                            ? "The compact layout includes matching additional properties. Only inspection and preservation are supported."
                            : "The compact layout supports inspection and preservation only.", model.Id),
                    AccessDesigner { HasDefinition: true } => AccessDiagnostics.Create("access.application.partial-designer",
                        "The designer tree is read inertly. Unknown/default properties and incremental deltas remain preserve-only; no events, expressions or controls are instantiated.", model.Id),
                    _ => AccessDiagnostics.Create("access.application.preserve-only",
                        "This application's native payload remains preserve-only; typed designer semantics are unqualified.", model.Id)
                };
                model.Diagnostics = Array.AsReadOnly(new[] { diagnostic });
                collection.AddNativeItem(model);
            }
            collection.CatalogStatus = AccessCatalogStatus.Decoded;
        }
        private static Dictionary<string, int>? ReadObjectDirectory(byte[] bytes) {
            Dictionary<string, int> result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            HashSet<int> slots = new HashSet<int>();
            if (bytes.Length < 4 || U32(bytes, 0) != 0) return null;
            int offset = 4;
            while (offset < bytes.Length) {
                if (bytes.Length - offset < 2 || bytes[offset] != 4) return null;
                int length = bytes[offset + 1]; offset += 2;
                if (length < 6 || (length & 1) != 0 || offset > bytes.Length - length) return null;
                string name;
                try { name = new System.Text.UnicodeEncoding(false, false, true).GetString(bytes, offset, length - 4); }
                catch (System.Text.DecoderFallbackException) { return null; }
                int slot = I32(bytes, offset + length - 4); offset += length;
                if (slot < 0 || !slots.Add(slot)) return null;
                if (result.ContainsKey(name)) return null; result.Add(name, slot);
            }
            return result;
        }
    }
}

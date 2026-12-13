using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        internal AccessNativeWriter RemoveApplicationObject(AccessApplicationObject target, long maximumBytes,
            CancellationToken cancellation, OfficeVbaProject? project, OfficeCompoundFile? compound) {
            var type = target.CatalogEntry.NativeType;
            string group = type switch {
                -32766 => "Scripts", -32768 => "Forms", -32764 => "Reports",
                _ => throw new NotSupportedException("Unsupported native application object.")
            };
            string directory = group + "/\u0003DirData";
            var parent = _catalog.SingleOrDefault(x => x.Type == 3 && x.Name == group);
            var objects = _catalog.Where(x => x.Type == type).ToArray();
            if (parent == null || !_tables.ContainsKey("MSysAccessStorage") ||
                !_applicationStreams.TryGetValue(directory, out var index) ||
                !_applicationStreams.TryGetValue("Databases/0/Blob", out var database) || database.Payload.Length != 0)
                throw new NotSupportedException("Application object removal requires the native application storage and empty database properties.");
            var slots = ReadObjectDirectory(index.Payload.GetBytes());
            int id = target.CatalogEntry.NativeId;
            if (slots == null || slots.Count != objects.Length ||
                objects.Any(x => x.ParentId != parent.Id || x.Flags != 0 || !slots.ContainsKey(x.Name)) ||
                !objects.Any(x => x.Id == id && x.Name == target.Name) || !slots.TryGetValue(target.Name, out int slot))
                throw new NotSupportedException("The application directory does not match the catalog.");
            string path = group + "/" + slot.ToString(System.Globalization.CultureInfo.InvariantCulture);
            var streams = new HashSet<string>(target.Streams.Select(s => s.Path), StringComparer.OrdinalIgnoreCase);
            if (target.StoragePath != path + "/" || !streams.Contains(path + "/Blob") ||
                streams.Count != (target is AccessDesigner ? 4 : 1))
                throw new NotSupportedException("The selected object has unqualified storage.");
            slots.Remove(target.Name);
            var replacements = new Dictionary<string, byte[]> { [directory] = WriteObjectDirectory(slots) };
            if (project != null) {
                if (!_applicationStreams.TryGetValue("VBA/AcessVBAData", out var metadata) || metadata.Payload.Length != 12 ||
                    AccessNativeBinary.I32(metadata.Payload.GetBytes(), 8) != project.Modules.Count + 1)
                    throw new NotSupportedException("The native Access class count does not match the project.");
                var changes = VbaStreamChanges(project, compound!);
                foreach (var pair in changes.Replacements) replacements.Add(pair.Key, pair.Value);
                streams.UnionWith(changes.Removals);
            }
            var writer = BuildApplicationStreamReplacement(replacements, maximumBytes, cancellation,
                streams, removeStorage: path);
            var catalog = _tables["MSysObjects"];
            var removals = new HashSet<uint>();
            using (var rows = new AccessNativeRowCursor(catalog, cancellation, rowLimit: MaxCatalogObjects)) {
                while (rows.Read(cancellation))
                    if (Convert.ToInt32(RequiredField(catalog, rows, "Id", cancellation)) == id) removals.Add(rows.CurrentPointer);
            }
            if (removals.Count != 1) throw new InvalidDataException("Expected a single application catalog record.");
            writer.MutateApplicationRows(this, catalog, Array.Empty<object?[]>(), removals);
            MutateApplicationPermissions(writer, parent.Id, objects.Select(x => x.Id).ToArray(), Array.Empty<object?[]>(),
                new HashSet<int> { id }, cancellation);
            return writer;
        }

        internal AccessNativeWriter AddApplicationObject(string group, short type, string name, byte[] payload,
            long maximumBytes, CancellationToken cancellation, byte[]? typeInfo = null) {
            var parent = _catalog.SingleOrDefault(x => x.Type == 3 && x.Name == group)
                ?? throw new NotSupportedException($"The native {group} namespace is unavailable.");
            var objects = _catalog.Where(x => x.Type == type).ToArray();
            string directoryPath = group + "/\u0003DirData";
            var slots = _applicationStreams.TryGetValue(directoryPath, out var directory)
                ? ReadObjectDirectory(directory.Payload.GetBytes()) : new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (slots == null || slots.Count != objects.Length ||
                objects.Any(x => x.ParentId != parent.Id || x.Flags != 0 || !slots.ContainsKey(x.Name)))
                throw new NotSupportedException($"The {group} directory does not match the catalog.");
            int slot = checked(slots.Values.DefaultIfEmpty(-1).Max() + 1);
            string path = group + "/" + slot.ToString(System.Globalization.CultureInfo.InvariantCulture) + "/";
            if (_applicationStreams.Keys.Any(key => key.StartsWith(path, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("A new application object would overwrite an existing storage.");
            slots.Add(name, slot);
            // Desktop ACE 14 script directories preserve insertion order, including
            // startup entries. Append only the new slot after the validated prefix.
            byte[] updatedDirectory = _document.Profile == AccessFormatProfile.Ace14 && type == -32766 && directory != null
                ? AppendDirectoryEntry(directory.Payload.GetBytes(), name, slot)
                : WriteObjectDirectory(slots);
            var replacements = new Dictionary<string, byte[]> {
                [directoryPath] = updatedDirectory,
                [path + "Blob"] = payload
            };
            if (typeInfo != null) {
                replacements[path + "TypeInfo"] = typeInfo;
                replacements[path + "PropData"] = AccessNativeDesigner.EmptyProperties();
            }
            if (_jetApplicationCompound != null || typeInfo != null) replacements[path + "BlobDelta"] = Array.Empty<byte>();
            var owner = _document.Catalog.Single(x => x.NativeId == parent.Id).Owner?.GetBytes()
                ?? throw new NotSupportedException("The application namespace owner is unavailable.");
            int id = checked(_catalog.Where(x => x.Id < 0).Select(x => x.Id).DefaultIfEmpty(int.MinValue).Max() + 1);
            if (id >= 0) throw new InvalidDataException("The application catalog identity space is exhausted.");
            var catalog = _tables["MSysObjects"];
            object?[] row = new object?[catalog.Columns.Count];
            SetNativeField(catalog, row, "Id", id);
            SetNativeField(catalog, row, "ParentId", parent.Id);
            SetNativeField(catalog, row, "Name", name);
            SetNativeField(catalog, row, "Type", type);
            SetNativeField(catalog, row, "Owner", owner);
            SetNativeField(catalog, row, "Flags", 0);
            SetNativeField(catalog, row, "DateCreate", _document.CreatedAt.ToOADate());
            SetNativeField(catalog, row, "DateUpdate", _document.CreatedAt.ToOADate());
            var additions = new List<object?[]> { row };
            var writer = BuildApplicationStreamReplacement(replacements, maximumBytes, cancellation);
            writer.MutateApplicationRows(this, catalog, additions, new HashSet<uint>());
            MutateApplicationPermissions(writer, parent.Id, objects.Select(x => x.Id).ToArray(), additions, new HashSet<int>(), cancellation);
            return writer;
        }
    }
}

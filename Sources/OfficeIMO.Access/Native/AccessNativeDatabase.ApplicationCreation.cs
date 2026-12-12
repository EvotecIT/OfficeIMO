namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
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
            var replacements = new Dictionary<string, byte[]> {
                [directoryPath] = WriteObjectDirectory(slots),
                [path + "Blob"] = payload
            };
            if (typeInfo != null) {
                replacements[path + "TypeInfo"] = typeInfo;
                // Two property sets, with no custom properties or attached class.
                var properties = new byte[22];
                properties[4] = 2;
                properties[5] = 1;
                properties[13] = 2;
                replacements[path + "PropData"] = properties;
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

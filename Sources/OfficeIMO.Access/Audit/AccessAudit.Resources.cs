using System.Globalization;

namespace OfficeIMO.Access {
    internal static partial class AccessAudit {
        private static void AddResources(IReadOnlyList<AccessResourceInfo> resources, List<AccessAuditObject> objects,
            CancellationToken cancellation) {
            var ids = new HashSet<int>();
            var parents = new Dictionary<int, List<AccessAuditProperty>>();
            AccessComplexDefinition? storage = null;
            foreach (var resource in resources) {
                cancellation.ThrowIfCancellationRequested();
                if (!ids.Add(resource.NativeId))
                    throw new InvalidDataException("Duplicate shared resource identity.");
                var properties = new List<AccessAuditProperty>();
                Add(properties, "nameSha256", DigestText(resource.Name));
                Add(properties, "typeSha256", DigestText(resource.Type));
                Add(properties, "extensionSha256", DigestText(resource.Extension));
                Add(properties, "recordSha256", DigestOpaque(resource.NativeRecord));
                var data = resource.Data;
                bool attachments = data?.Definition.Kind == AccessComplexKind.Attachment;
                objects.Add(new AccessAuditObject("resource", resource.NativeId.ToString(CultureInfo.InvariantCulture),
                    attachments ? "encoded" : "opaque", properties.AsReadOnly()));
                if (data == null || !attachments) continue;
                storage ??= data.Definition;
                if (storage != data.Definition || parents.ContainsKey(data.ForeignKey))
                    throw new InvalidDataException("Ambiguous shared resource attachment ownership.");
                parents.Add(data.ForeignKey, properties);
            }
            if (storage == null) return;

            // Scan the backing table once. Never unpack the file or follow a stored URL.
            int remaining = storage.Table.Database.MaxCatalogObjects;
            var counts = new Dictionary<int, int>();
            using var rows = new AccessNativeRowCursor(storage.Table, cancellation);
            while (rows.Read(cancellation)) {
                if (rows.GetValue(storage.ForeignOrdinal, cancellation) is not int key)
                    throw new InvalidDataException("Invalid shared resource attachment key.");
                if (!parents.TryGetValue(key, out var properties)) continue;
                if (remaining-- == 0)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Access, nameof(AccessLoadOptions.MaxCatalogObjects), storage.Table.Database.MaxCatalogObjects, message: "Shared resource attachments exceed MaxCatalogObjects.");
                counts.TryGetValue(key, out int ordinal);
                counts[key] = ordinal + 1;
                string prefix = Indexed("attachments", ordinal);
                var attachment = new AccessAttachment(storage.Table, rows.Current, cancellation);
                Add(properties, prefix + ".nameSha256", DigestText(attachment.FileName));
                Add(properties, prefix + ".typeSha256", DigestText(attachment.FileType));
                Add(properties, prefix + ".urlSha256", DigestText(attachment.FileUrl));
                Add(properties, prefix + ".flags", attachment.Flags);
                Add(properties, prefix + ".timestamp", attachment.TimeStamp?.ToString("O", CultureInfo.InvariantCulture));
                var bytes = attachment.GetEncodedBytes();
                Add(properties, prefix + ".encodedLength", bytes.Length);
                Add(properties, prefix + ".encodedSha256", Digest(bytes));
            }
            foreach (var pair in parents) {
                counts.TryGetValue(pair.Key, out int count);
                Add(pair.Value, "attachmentCount", count);
            }
        }
    }
}

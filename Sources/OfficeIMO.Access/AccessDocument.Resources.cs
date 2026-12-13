using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private static readonly byte[] PngHeader = {
            20, 0, 0, 0, 1, 0, 0, 0, 4, 0, 0, 0, (byte)'p', 0, (byte)'n', 0, (byte)'g', 0, 0, 0
        };

        internal AccessResourceInfo AddResourcePng(string name, byte[] png, CancellationToken token) =>
            WithApplicationStorage(target => target.AddResourcePngCore(name, png, token), token);

        private AccessResourceInfo AddResourcePngCore(string name, byte[] png, CancellationToken token) {
            EnsureMutationAllowed();
            token.ThrowIfCancellationRequested();
            AccessDesign.ValidateName(name);
            if (png == null) throw new ArgumentNullException(nameof(png));
            if (Resources.Any(r => string.Equals(r.Name, name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("A resource with this name already exists.", nameof(name));
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (Profile is not (AccessFormatProfile.Ace12 or AccessFormatProfile.Ace14) || native is not { DecodeApplicationObjects: true, SelectedTables: null,
                    ResourceDefinition.Kind: AccessComplexKind.Attachment })
                throw new NotSupportedException("The database has no shared resource catalog. Set IncludeSharedResources when creating it, or load a complete ACE 12 or ACE 14 database that has one.");
            ValidateSourceIdentity(token);
            var options = new OfficeVbaEditOptions();
            ValidateNativeApplicationMutation(options);
            var encoded = EncodeResourcePng(native, png, token);
            var table = native.Definition(Catalog["MSysResources"].NativeId, "MSysResources", token);
            var storage = native.ResourceAttachments();
            long limit = Math.Min(int.MaxValue, Math.Max(_inputLimit, native.Snapshot().Length) + options.MaxProjectBytes);
            AccessNativeWriter plan;
            int id, parent;
            using (native.PreserveMutationMetadataAllowance())
                plan = AccessNativeWriter.AddPng(native, table, storage, name, encoded, limit, token, out id, out parent);
            return InstallResource(plan, options, limit, id, encoded, token, name, parent);
        }

        private static byte[] EncodeResourcePng(AccessNativeDatabase native, byte[] png, CancellationToken token) {
            if (png.Length > Math.Min(native.MaxMetadataBytes, native.MaxValueBytes) - 28)
                throw new InvalidDataException("The PNG attachment exceeds the native value or metadata limit.");
            var bytes = (byte[])png.Clone();
            if (!IsResourcePng(bytes, token)) throw new ArgumentException("Supply a valid PNG image.", nameof(png));
            var encoded = new byte[28 + bytes.Length];
            int length = encoded.Length - 8;
            for (int i = 0; i < 4; i++) encoded[4 + i] = (byte)(length >> (8 * i));
            PngHeader.CopyTo(encoded, 8);
            bytes.CopyTo(encoded, 28);
            return encoded;
        }

        internal void ReplaceResourcePng(AccessResourceInfo resource, AccessComplexValue data, byte[] png, CancellationToken token) {
            EnsureMutationAllowed();
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (Profile is not (AccessFormatProfile.Ace12 or AccessFormatProfile.Ace14) || native is not { DecodeApplicationObjects: true, SelectedTables: null } ||
                !Resources.Contains(resource) || resource.Type != "img" || resource.Extension != "png" ||
                data.Definition.Kind != AccessComplexKind.Attachment || data.ForeignKey <= 0 ||
                Resources.Count(r => r.NativeId == resource.NativeId || r.Data?.ForeignKey == data.ForeignKey) != 1)
                throw new NotSupportedException("Choose a local ACE 12 or ACE 14 PNG image with unambiguous resource storage.");

            ValidateSourceIdentity(token);
            var options = new OfficeVbaEditOptions();
            ValidateNativeApplicationMutation(options);
            var encoded = EncodeResourcePng(native, png, token);
            var current = native.ResourceAttachments(data.Definition);
            var field = current.Columns.SingleOrDefault(c => c.Name == "FileData");
            if (field == null || field.Type != 11)
                throw new NotSupportedException("Expected a long binary resource attachment.");

            uint pointer;
            byte[] original;
            using (var rows = new AccessNativeRowCursor(current, token, data.Definition.ForeignOrdinal, data.ForeignKey)) {
                if (!rows.Read(token)) throw new NotSupportedException("The PNG resource has no attachment.");
                pointer = rows.CurrentPointer;
                var attachment = new AccessAttachment(current, rows.Current, token);
                if (attachment.FileType != "png" || !string.IsNullOrEmpty(attachment.FileUrl))
                    throw new NotSupportedException("Only local PNG attachments can be replaced.");
                original = attachment.GetEncodedBytes();
                if (rows.Read(token)) throw new NotSupportedException("The PNG resource has multiple attachments.");
            }

            // DAO stores a raw PNG after an eight-byte envelope and a twenty-byte
            // attachment header containing the terminated UTF-16 extension.
            if (original.Length < 28 || !original.Skip(8).Take(20).SequenceEqual(PngHeader) ||
                AccessNativeBinary.I32(original, 0) != 0 || AccessNativeBinary.I32(original, 4) != original.Length - 8 ||
                !IsResourcePng(original.Skip(28).ToArray(), token))
                throw new NotSupportedException("Expected a complete raw PNG attachment.");
            if (original.SequenceEqual(encoded)) return;

            long limit = Math.Min(int.MaxValue, Math.Max(_inputLimit, native.Snapshot().Length) + options.MaxProjectBytes);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = AccessNativeWriter.BuildBinaryReplacements(native, current, field,
                    new Dictionary<uint, byte[]> { [pointer] = encoded }, limit, token);
            InstallResource(plan, options, limit, resource.NativeId, encoded, token);
        }

        private AccessResourceInfo InstallResource(AccessNativeWriter plan, OfficeVbaEditOptions options, long limit,
            int id, byte[] encoded, CancellationToken token, string? addedName = null, int parent = 0) {
            CheckRecoveryBudget(options.MaxRecoveryBytes, checked(2 * plan.Length + (_mutation?.ProjectBytes?.Length ?? 0)));
            using var candidate = OpenCandidate(plan, limit, token);
            var updated = candidate.Resources.ToDictionary(r => r.NativeId);
            var saved = updated[id];
            bool adding = addedName != null;
            var attachment = saved.Data?.EnumerateAttachments(token).Single();
            if (updated.Count != Resources.Count + (adding ? 1 : 0) || attachment == null ||
                !attachment.GetEncodedBytes().SequenceEqual(encoded) ||
                adding && (saved.Name != addedName || saved.Type != "img" || saved.Extension != "png" ||
                    saved.Data!.ForeignKey != parent || attachment.FileName != addedName + ".png" || attachment.FileType != "png"))
                throw new InvalidDataException("The image did not survive native serialization.");

            // Keep existing resource handles live and rebind all parent rows to
            // the same backing definition, including when rolling back an edit.
            var before = Resources.Select(r => r.Data).ToArray();
            foreach (var resource in Resources)
                if (!resource.NativeRecord.ContentEquals(updated[resource.NativeId].NativeRecord))
                    throw new InvalidDataException("An existing resource catalog entry changed.");
            token.ThrowIfCancellationRequested();
            InstallSchema(candidate, plan, Catalog["MSysResources"].Id, adding ? "resource.add" : "resource.png", () => {
                foreach (var resource in Resources) resource.Data = updated[resource.NativeId].Data;
                if (adding) Resources.Items.Add(saved);
            }, () => {
                if (adding) {
                    Resources.Items.Remove(saved);
                    saved.Data = null;
                }
                for (int i = 0; i < before.Length; i++) Resources[i].Data = before[i];
            });
            return saved;
        }

        private static bool IsResourcePng(byte[] data, CancellationToken token) =>
            OfficeImageReader.TryValidateContent(data, null, token, out var info) && info.Format == OfficeImageFormat.Png;
    }
}

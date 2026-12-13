using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void ReplaceResourcePng(AccessResourceInfo resource, AccessComplexValue data, byte[] png, CancellationToken token) {
            EnsureMutationAllowed();
            var native = _mutation?.ReadProjection ?? NativeDatabase;
            if (Profile != AccessFormatProfile.Ace14 || native is not { DecodeApplicationObjects: true, SelectedTables: null } ||
                !Resources.Contains(resource) || resource.Type != "img" || resource.Extension != "png" ||
                data.Definition.Kind != AccessComplexKind.Attachment || data.ForeignKey <= 0 ||
                Resources.Count(r => r.NativeId == resource.NativeId || r.Data?.ForeignKey == data.ForeignKey) != 1)
                throw new NotSupportedException("Choose a local ACE 14 PNG image with unambiguous resource storage.");

            ValidateSourceIdentity(token);
            var options = new OfficeVbaWriteOptions();
            ValidateNativeApplicationMutation(options);
            const int prefix = 28;
            if (png.Length > Math.Min(native.MaxMetadataBytes, native.MaxValueBytes) - prefix)
                throw new InvalidDataException("The PNG attachment exceeds the native value or metadata limit.");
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
            if (original.Length < prefix || !original.Skip(8).Take(20).SequenceEqual(new byte[] {
                20,0,0,0, 1,0,0,0, 4,0,0,0, 112,0,110,0,103,0,0,0 }) ||
                AccessNativeBinary.I32(original, 0) != 0 || AccessNativeBinary.I32(original, 4) != original.Length - 8 ||
                !IsResourcePng(original.Skip(prefix).ToArray(), token))
                throw new NotSupportedException("Expected a complete raw PNG attachment.");
            var bytes = (byte[])png.Clone();
            if (!IsResourcePng(bytes, token)) throw new ArgumentException("Supply a valid PNG image.", nameof(png));
            var encoded = new byte[prefix + bytes.Length];
            Array.Copy(original, encoded, prefix);
            int length = encoded.Length - 8;
            for (int i = 0; i < 4; i++) encoded[4 + i] = (byte)(length >> (8 * i));
            bytes.CopyTo(encoded, prefix);
            if (original.SequenceEqual(encoded)) return;

            long limit = Math.Min(int.MaxValue, Math.Max(_inputLimit, native.Snapshot().Length) + options.MaximumProjectBytes);
            AccessNativeWriter plan;
            using (native.PreserveMutationMetadataAllowance())
                plan = AccessNativeWriter.BuildBinaryReplacements(native, current, field,
                    new Dictionary<uint, byte[]> { [pointer] = encoded }, limit, token);
            CheckRecoveryBudget(options.MaximumRecoveryBytes, checked(2 * plan.Length + (_mutation?.ProjectBytes?.Length ?? 0)));
            using var candidate = OpenCandidate(plan, limit, token);
            var saved = candidate.Resources.Single(r => r.NativeId == resource.NativeId);
            if (candidate.Resources.Count != Resources.Count || saved.Data == null ||
                !saved.Data.EnumerateAttachments(token).Single().GetEncodedBytes().SequenceEqual(encoded))
                throw new InvalidDataException("The replacement image did not survive native serialization.");
            // All resource parents share the same backing definition. Rebind the
            // entire set together so inspection and rollback see one snapshot.
            var before = Resources.Select(r => r.Data).ToArray();
            var after = candidate.Resources.Select(r => r.Data).ToArray();
            for (int i = 0; i < Resources.Count; i++)
                if (!Resources[i].NativeRecord.ContentEquals(candidate.Resources[i].NativeRecord))
                    throw new InvalidDataException("A resource catalog entry changed during attachment replacement.");
            void Apply(AccessComplexValue?[] values) {
                for (int i = 0; i < Resources.Count; i++) Resources[i].Data = values[i];
            }
            token.ThrowIfCancellationRequested();
            InstallSchema(candidate, plan, Catalog["MSysResources"].Id, "resource.png", () => Apply(after), () => Apply(before));
        }

        private static bool IsResourcePng(byte[] data, CancellationToken token) =>
            OfficeImageReader.TryValidateContent(data, null, token, out var info) && info.Format == OfficeImageFormat.Png;
    }
}

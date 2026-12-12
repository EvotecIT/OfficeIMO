using OfficeIMO.Core.Internal;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        private static bool IsCompact(byte[] bytes) => bytes.Length >= 10 && U16(bytes, 0) == 19 &&
            U16(bytes, 2) == 19 && U32(bytes, 4) == 0;

        private static void WriteCompactProperty(BinaryWriter writer, int id, byte[] payload) {
            writer.Write(checked((byte)id));
            if (id >= 206) {
                if (payload.Length < 255) writer.Write((byte)payload.Length);
                else {
                    writer.Write((byte)255);
                    writer.Write(checked((ushort)payload.Length));
                }
            }
            writer.Write(payload);
        }

        private static byte[] ReplaceCompactProperty(byte[] bytes, AccessDesignerNode target, uint id,
            byte[]? value, int maximumBytes) {
            int End(AccessDesignerProperty property) => checked(property.PayloadOffset + property.Payload.Length);
            if (target.Properties.Count == 0) throw new NotSupportedException("A compact designer requires an explicit property list.");
            var next = target.Properties.FirstOrDefault(x => x.NativeId >= id);
            int offset = next == null ? End(target.Properties.Last()) : next.RecordOffset;
            int end = next != null && next.NativeId == id ? End(next) : offset;
            using var output = new OfficeBoundedMemoryStream(maximumBytes);
            using var writer = new BinaryWriter(output);
            writer.Write(bytes, 0, offset);
            if (value != null) WriteCompactProperty(writer, (int)id, value);
            writer.Write(bytes, end, bytes.Length - end);
            writer.Flush();
            return output.ToArray();
        }

        private static AccessDesignerNode? ReadCompact(byte[] bytes, int limit, CancellationToken cancellation) {
            int offset = 8, count = 0;
            int Take(int length) {
                if (length < 0 || length > bytes.Length - offset) throw new InvalidDataException("Compact designer record is truncated.");
                int start = offset;
                offset += length;
                return start;
            }
            AccessDesignerNode Node(int depth) {
                if (++count > limit || depth > 64) throw new InvalidDataException("Compact designer limit exceeded.");
                ushort kind = U16(bytes, Take(2));
                var properties = new List<AccessDesignerProperty>();
                var children = new List<AccessDesignerNode>();
                while (true) {
                    cancellation.ThrowIfCancellationRequested();
                    int start = Take(1);
                    byte id = bytes[start];
                    if (id >= 253) {
                        int n = id == 253 ? 0 : id == 254 ? 1 : U16(bytes, Take(2));
                        if (n > limit - count) throw new InvalidDataException("Compact child limit exceeded.");
                        for (int i = 0; i < n; i++) children.Add(Node(depth + 1));
                        return new AccessDesignerNode(kind, properties.ToArray(), children.ToArray());
                    }
                    if (++count > limit) throw new InvalidDataException("Compact property limit exceeded.");
                    if (properties.Count != 0 && properties.Last().NativeId >= id)
                        throw new InvalidDataException("Compact property identities must be unique and ordered.");
                    (int code, int type) = (kind, id) switch {
                        (159, 1) => (175, 1),
                        (159, 2) => (176, 1),
                        (159, 220) => (27, 12),
                        (157 or 158, 0) => (75, 1),
                        (150 or 151, 227) => (77, 12),
                        (100 or 104, 223) or (106, 239) or (109, 242) => (126, 12),
                        (106, 226) or (109, 227) => (86, 12),
                        (150, 48) => (147, 2),
                        (150 or 151, 99) => (150, 3),
                        (150 or 151, 208) or (152 or 153 or 154 or 155 or 156 or 157 or 158, 231) or (100, 234) or (104, 245) or (106, 244) or (109, 250) => (376, 9),
                        (150 or 151, 220) => (156, 12),
                        (150 or 151 or 100 or 104, 221) => (17, 12),
                        (152 or 153 or 154 or 155 or 156 or 157 or 158, 96) => (44, 3),
                        (152 or 153 or 154 or 155 or 156 or 157 or 158, 223) or (100 or 104 or 106 or 109, 220) => (20, 10),
                        (100 or 104 or 106 or 109, 96) => (54, 3),
                        (100 or 104 or 106 or 109, 97) => (141, 3),
                        (100 or 104 or 106 or 109, 98) => (150, 3),
                        (100 or 104 or 106 or 109, 99) => (44, 3),
                        (106 or 109, 221) => (27, 12),
                        _ => throw new InvalidDataException("Unqualified compact designer property.")
                    };
                    int length = type == 1 ? 0 : type == 2 ? 1 : id < 206 ? 2 : bytes[Take(1)];
                    if (length == 255) length = U16(bytes, Take(2));
                    var payload = new byte[length];
                    Buffer.BlockCopy(bytes, Take(length), payload, 0, length);
                    var property = new AccessDesignerProperty(id, (ushort)code, (uint)type, type is 1 or 2 ? 1U : type == 9 ? 0U : 4U, payload, Decode((uint)type, payload), start, offset - length);
                    properties.Add(property);
                }
            }
            try {
                var root = Node(0);
                return offset == bytes.Length && root.NativeKind is 150 or 151 ? root : null;
            } catch (InvalidDataException) { return null; }
        }
    }
}

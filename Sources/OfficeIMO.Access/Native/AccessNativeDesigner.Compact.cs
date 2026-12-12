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
            Dictionary<AccessDesignerProperty, int> offsets, byte[]? value, int maximumBytes) {
            int End(AccessDesignerProperty property) {
                int start = offsets[property];
                int prefix = property.NativeId < 206 ? 1 : bytes[start + 1] == 255 ? 4 : 2;
                return checked(start + prefix + property.Payload.Length);
            }
            if (target.Properties.Count == 0) throw new NotSupportedException("A compact designer requires an explicit property list.");
            var next = target.Properties.FirstOrDefault(x => x.NativeId >= id);
            int offset = next == null ? End(target.Properties.Last()) : offsets[next];
            int end = next != null && next.NativeId == id ? End(next) : offset;
            using var output = new OfficeBoundedMemoryStream(maximumBytes);
            using var writer = new BinaryWriter(output);
            writer.Write(bytes, 0, offset);
            if (value != null) WriteCompactProperty(writer, (int)id, value);
            writer.Write(bytes, end, bytes.Length - end);
            writer.Flush();
            return output.ToArray();
        }

        private static AccessDesignerNode? ReadCompact(byte[] bytes, int limit, CancellationToken cancellation,
            out Dictionary<AccessDesignerProperty, int> offsets) {
            var positions = new Dictionary<AccessDesignerProperty, int>();
            offsets = positions;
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
                        (159, 220) => (27, 12),
                        (157, 0) => (75, 1),
                        (150 or 151, 227) => (77, 12),
                        (100, 223) or (109, 242) => (126, 12),
                        (109, 227) => (86, 12),
                        (150 or 151, 99) => (150, 3),
                        (150 or 151, 208) or (152 or 157, 231) or (100, 234) or (104, 245) or (109, 250) => (376, 9),
                        (150 or 151, 220) => (156, 12),
                        (150 or 151 or 100 or 104, 221) => (17, 12),
                        (152 or 157, 96) => (44, 3),
                        (152 or 157, 223) or (100 or 104 or 109, 220) => (20, 10),
                        (100 or 104 or 109, 96) => (54, 3),
                        (100 or 104 or 109, 97) => (141, 3),
                        (100 or 104 or 109, 98) => (150, 3),
                        (100 or 104 or 109, 99) => (44, 3),
                        (109, 221) => (27, 12),
                        _ => throw new InvalidDataException("Unqualified compact designer property.")
                    };
                    int length = type == 1 ? 0 : id < 206 ? 2 : bytes[Take(1)];
                    if (length == 255) length = U16(bytes, Take(2));
                    var payload = new byte[length];
                    Buffer.BlockCopy(bytes, Take(length), payload, 0, length);
                    var property = new AccessDesignerProperty(id, (ushort)code, (uint)type, type == 1 ? 1U : type == 9 ? 0U : 4U, payload, Decode((uint)type, payload));
                    positions.Add(property, start);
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

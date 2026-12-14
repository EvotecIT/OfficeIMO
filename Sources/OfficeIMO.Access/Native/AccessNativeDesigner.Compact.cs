using OfficeIMO.Core.Internal;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        private static bool IsCompact(byte[] bytes) => bytes.Length >= 10 && U16(bytes, 0) == 19 &&
            U16(bytes, 2) == 19 && U32(bytes, 4) == 0;

        private static void WriteCompactProperty(BinaryWriter writer, int id, byte[] payload, bool variableLength = false) {
            writer.Write(checked((byte)id));
            if (variableLength || id >= 206) {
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
            using var output = new OfficeBoundedContentStream(maximumBytes);
            using var writer = new BinaryWriter(output);
            writer.Write(bytes, 0, offset);
            if (value != null) WriteCompactProperty(writer, (int)id, value);
            writer.Write(bytes, end, bytes.Length - end);
            writer.Flush();
            return output.ToArray();
        }

        private static AccessDesignerNode? ReadCompact(byte[] bytes, int limit, CancellationToken cancellation) {
            int offset = 8, count = 0;
            bool extendedCompact = false;
            (int Code, int Type) AdditionalProperty(ushort kind, byte id) {
                // Compact version 19 forms and reports can store control defaults before the
                // Detail section. Their property IDs are local to the node kind.
                var record = (kind, id) switch {
                    (151, 2) => (143, 1),
                    (151, 58) => (282, 2),
                    (151, 60) => (283, 2),
                    (151, 235) => (190, 11),
                    (151, 236) => (191, 11),
                    (150 or 151, 20) => (314, 1),
                    (150 or 151, 28) => (373, 1),
                    (150 or 151, 61) => (309, 2),
                    (150 or 151, 66) => (318, 2),
                    (150 or 151, 98) => (42, 3),
                    (150 or 151, 101) => (161, 3),
                    (150 or 151, 103) => (158, 3),
                    (150 or 151, 106) => (129, 3),
                    (150 or 151, 107) => (12, 3),
                    (150 or 151, 160) => (319, 4),
                    (150 or 151, 206) => (364, 8),
                    (150 or 151, 209) => (377, 11),
                    (150 or 151, 231) => (160, 10),
                    (100, 50) => (29, 2),
                    (100, 56) or (109, 60) or (111, 58) => (243, 2),
                    (100, 100) or (109, 105) or (111, 108) => (35, 3),
                    (100 or 109, 157) or (111, 158) => (8, 4),
                    (100, 158) or (109, 159) or (111, 160) => (204, 4),
                    (100, 222) or (109, 232) or (111, 234) => (34, 10),
                    (109, 17) => (358, 1),
                    (106, 55) or (109, 61) or (111, 59) => (11, 2),
                    (109, 103) or (111, 106) => (52, 3),
                    (100 or 111, 53) or (109, 55) => (159, 2),
                    (109, 70) or (111, 68) => (379, 2),
                    _ => (0, 0)
                };
                if (record == (0, 0)) return (CompactEventCode(kind, id), 12);
                extendedCompact = true;
                return record;
            }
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
                        return new AccessDesignerNode(kind, properties.ToArray(), children.ToArray(), extendedCompact);
                    }
                    if (++count > limit) throw new InvalidDataException("Compact property limit exceeded.");
                    if (properties.Count != 0 && properties.Last().NativeId >= id)
                        throw new InvalidDataException("Compact property identities must be unique and ordered.");
                    (int code, int type) = (kind, id) switch {
                        (159, 1) => (175, 1),
                        (159, 2) => (176, 1),
                        (159, 48) => (75, 2),
                        (159, 220) => (27, 12),
                        (152 or 157 or 158, 0) => (75, 1),
                        (150, 48) => (147, 2),
                        (150 or 151, 99) => (150, 3),
                        (150 or 151, 208) or (152 or 153 or 154 or 155 or 156 or 157 or 158, 231) or (100, 234) or (104, 245) or (106, 244) or (109, 250) => (376, 9),
                        (151, 234) => (189, 11),
                        (150 or 151, 220) => (156, 12),
                        (150 or 151 or 100 or 104, 221) => (17, 12),
                        (152 or 153 or 154 or 155 or 156 or 157 or 158, 96) => (44, 3),
                        (152 or 153 or 154 or 155 or 156 or 157 or 158, 223) or (100 or 104 or 106 or 109, 220) => (20, 10),
                        (100 or 104 or 106 or 109, 96) => (54, 3),
                        (100 or 104 or 106 or 109, 97) => (141, 3),
                        (100 or 104 or 106 or 109, 98) => (150, 3),
                        (100 or 104 or 106 or 109, 99) => (44, 3),
                        (104 or 106, 105) or (109, 107) => (261, 3),
                        (106 or 109, 221) => (27, 12),
                        (111, 99) => (54, 3),
                        (111, 100) => (141, 3),
                        (111, 101) => (150, 3),
                        (111, 102) => (44, 3),
                        (111, 110) => (261, 3),
                        (111, 188) => (346, 12),
                        (111, 190) => (376, 9),
                        (111, 220) => (20, 10),
                        (111, 221) => (27, 12),
                        (111, 222) => (93, 10),
                        (111, 223) => (91, 12),
                        _ => AdditionalProperty(kind, id)
                    };
                    int length = type switch { 1 => 0, 2 => 1, 3 => 2, 4 => 4, _ => bytes[Take(1)] };
                    if (length == 255) length = U16(bytes, Take(2));
                    if ((type == 8 && length != 8) || (type == 9 && length != 16) ||
                        (type is 10 or 12 && (length & 1) != 0))
                        throw new InvalidDataException("Invalid compact designer property length.");
                    var payload = new byte[length];
                    Buffer.BlockCopy(bytes, Take(length), payload, 0, length);
                    var property = new AccessDesignerProperty(id, (ushort)code, (uint)type, type switch {
                        1 or 2 => 1U,
                        8 => 8U,
                        9 => 0U,
                        11 when code is 189 or 190 or 191 => 0U,
                        10 when code is 34 or 160 => 64U,
                        _ => 4U
                    }, payload, Decode((uint)type, payload), start, offset - length);
                    properties.Add(property);
                }
            }
            try {
                var root = Node(0);
                if (offset != bytes.Length || root.NativeKind is not (150 or 151)) return null;
                return root;
            } catch (InvalidDataException) { return null; }
        }
    }
}

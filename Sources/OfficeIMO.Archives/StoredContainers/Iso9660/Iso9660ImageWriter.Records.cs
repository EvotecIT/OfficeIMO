using System.Buffers.Binary;
using System.Text;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

internal sealed partial class Iso9660ImageWriter {
    private void WriteDescriptor(Stream output, Layout layout, uint blocks) {
        byte[] bytes = Header(layout.Joliet ? (byte)2 : (byte)1);
        if (layout.Joliet) {
            bytes[88] = (byte)'%'; bytes[89] = (byte)'/'; bytes[90] = (byte)'E';
        }
        WriteIdentifier(bytes.AsSpan(8, 32), "OFFICEIMO", layout.Joliet);
        WriteIdentifier(bytes.AsSpan(40, 32), "OFFICEIMO", layout.Joliet);
        Both32(bytes.AsSpan(80), blocks);
        Both16(bytes.AsSpan(120), 1);
        Both16(bytes.AsSpan(124), 1);
        Both16(bytes.AsSpan(128), Sector);
        Both32(bytes.AsSpan(132), (uint)layout.PathBytes);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(140), layout.TypeL);
        BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(148), layout.TypeM);
        var root = new RecordPlan(layout.Directories[0], new byte[] { 0 }, null, false).Encode();
        root.AsSpan().CopyTo(bytes.AsSpan(156));
        for (int offset = 190; offset <= 574; offset += 128)
            WriteIdentifier(bytes.AsSpan(offset, 128), offset == 574 ? "OFFICEIMO" : string.Empty, layout.Joliet);
        for (int offset = 702; offset <= 776; offset += 37) WriteIdentifier(bytes.AsSpan(offset, 37), string.Empty, layout.Joliet);
        DateTimeOffset time = _options.Timestamp ?? DefaultTime;
        WriteTime(bytes.AsSpan(813, 17), time, longForm: true);
        WriteTime(bytes.AsSpan(830, 17), time, longForm: true);
        bytes.AsSpan(847, 16).Fill((byte)'0');
        bytes.AsSpan(864, 16).Fill((byte)'0');
        bytes[881] = 1;
        output.Write(bytes, 0, bytes.Length);
    }

    private static void WriteIdentifier(Span<byte> destination, string value, bool joliet) {
        for (int i = joliet ? 1 : 0; i < destination.Length; i += joliet ? 2 : 1) destination[i] = (byte)' ';
        (joliet ? Encoding.BigEndianUnicode : Encoding.ASCII).GetBytes(value).AsSpan().CopyTo(destination);
    }

    private static byte[] Header(byte type) {
        var bytes = new byte[Sector];
        bytes[0] = type; bytes[1] = (byte)'C'; bytes[2] = (byte)'D'; bytes[3] = (byte)'0';
        bytes[4] = (byte)'0'; bytes[5] = (byte)'1'; bytes[6] = 1;
        return bytes;
    }

    private static void WriteHeader(Stream output, byte type) {
        byte[] bytes = Header(type);
        output.Write(bytes, 0, bytes.Length);
    }

    private sealed class RecordPlan {
        private static readonly byte[] SharingIndicator = { (byte)'S', (byte)'P', 7, 1, 0xBE, 0xEF, 0 };
        private static readonly byte[] Extension = RockRidgeExtension();
        private readonly View _target;
        private readonly byte[] _identifier;
        private readonly byte[] _inline;
        private readonly byte[]? _continued;
        private uint _continuation;

        internal RecordPlan(View target, byte[] identifier, View? rr, bool rootDot, bool alternateName = false) {
            _target = target; _identifier = identifier;
            _inline = Array.Empty<byte>();
            if (rr != null) {
                byte[] fields = RockRidgeFields(rr, rootDot, alternateName);
                int initial = rootDot ? SharingIndicator.Length : 0;
                if (RoundUp(BaseSize + initial + fields.Length, 2) <= 254)
                    _inline = rootDot ? SharingIndicator.Concat(fields).ToArray() : fields;
                else {
                    _inline = new byte[initial + 28];
                    if (rootDot) SharingIndicator.CopyTo(_inline, 0);
                    _continued = fields;
                }
            }
        }

        private int BaseSize => 33 + _identifier.Length + ((_identifier.Length & 1) == 0 ? 1 : 0);
        internal int Size => (int)RoundUp(BaseSize + _inline.Length, 2);

        internal void AssignContinuation(ref long offset) {
            if (_continued == null) return;
            _continuation = BlockAt(offset);
            offset += RoundUp(_continued.Length);
        }

        internal void WriteContinuation(Stream output) {
            if (_continued == null) return;
            output.Write(_continued, 0, _continued.Length);
            WriteZeros(output, RoundUp(_continued.Length) - _continued.Length);
        }

        internal byte[] Encode() {
            var bytes = new byte[Size];
            bytes[0] = (byte)bytes.Length;
            Both32(bytes.AsSpan(2), _target.Block);
            Both32(bytes.AsSpan(10), _target.Length);
            WriteTime(bytes.AsSpan(18, 7), _target.Node.Time);
            bytes[25] = _target.Node.Directory ? (byte)2 : (byte)0;
            Both16(bytes.AsSpan(28), 1);
            bytes[32] = (byte)_identifier.Length;
            _identifier.CopyTo(bytes, 33);
            _inline.CopyTo(bytes, BaseSize);
            if (_continued != null) {
                int start = BaseSize + _inline.Length - 28;
                Span<byte> ce = bytes.AsSpan(start, 28);
                ce[0] = (byte)'C'; ce[1] = (byte)'E'; ce[2] = 28; ce[3] = 1;
                Both32(ce.Slice(4), _continuation);
                Both32(ce.Slice(20), (uint)_continued.Length);
            }
            return bytes;
        }

        private static byte[] RockRidgeFields(View view, bool rootDot, bool alternateName) {
            Node entry = view.Node;
            using var fields = new MemoryStream();
            if (rootDot) fields.Write(Extension, 0, Extension.Length);
            var px = Field("PX", 44);
            Both32(px.AsSpan(4), (uint)(entry.Entry?.Mode ?? ArchiveWriteEntry.DefaultDirectoryMode)
                | (entry.Directory ? 0x4000u : entry.Entry!.Kind == ArchiveEntryKind.SymbolicLink ? 0xA000u : 0x8000u));
            Both32(px.AsSpan(12), entry.Directory ? (uint)(2 + entry.Children.Values.Count(child => child.Directory)) : 1u);
            Both32(px.AsSpan(36), (uint)view.Serial);
            fields.Write(px, 0, px.Length);

            bool fractional = entry.Time.Ticks % TimeSpan.TicksPerSecond >= TimeSpan.TicksPerSecond / 100;
            var tf = Field("TF", fractional ? 22 : 12);
            tf[4] = fractional ? (byte)0x82 : (byte)2;
            WriteTime(tf.AsSpan(5), entry.Time, longForm: fractional);
            fields.Write(tf, 0, tf.Length);
            if (alternateName) {
                byte[] utf8 = RockRidgeEncoding.GetBytes(entry.Name);
                for (int start = 0; start < utf8.Length;) {
                    int length = Math.Min(250, utf8.Length - start);
                    var nm = Field("NM", 5 + length);
                    nm[4] = start + length < utf8.Length ? (byte)1 : (byte)0;
                    Array.Copy(utf8, start, nm, 5, length);
                    fields.Write(nm, 0, nm.Length);
                    start += length;
                }
            }
            if (!entry.Directory && entry.Entry!.Kind == ArchiveEntryKind.SymbolicLink) WriteLink(fields, entry.Entry.LinkTarget!);
            // SUSP §4 permits omitting ST when fewer than four bytes remain. The only possible
            // unused byte here is the ISO directory-record alignment byte.
            return fields.ToArray();
        }

        /// <summary>Writes a link target as SL fields: one component record per path part, splitting long parts and long
        /// targets across records and fields with the continue flags.</summary>
        private static void WriteLink(MemoryStream fields, string target) {
            const int MaximumBody = 250;
            var body = new MemoryStream();
            void Flush(bool continues) {
                var sl = Field("SL", 5 + (int)body.Length);
                sl[4] = continues ? (byte)1 : (byte)0;
                body.ToArray().CopyTo(sl, 5);
                fields.Write(sl, 0, sl.Length);
                body.SetLength(0);
            }
            void Component(byte flags, byte[] text, int start, int length) {
                if (body.Length + 2 + length > MaximumBody) Flush(continues: true);
                body.WriteByte(flags);
                body.WriteByte((byte)length);
                body.Write(text, start, length);
            }
            if (target.StartsWith("/", StringComparison.Ordinal)) Component(8, Array.Empty<byte>(), 0, 0);
            foreach (string part in target.Split('/')) {
                if (part.Length == 0) continue;
                if (part == ".") { Component(2, Array.Empty<byte>(), 0, 0); continue; }
                if (part == "..") { Component(4, Array.Empty<byte>(), 0, 0); continue; }
                byte[] text = RockRidgeEncoding.GetBytes(part);
                for (int start = 0; start < text.Length;) {
                    int length = Math.Min(MaximumBody - 2, text.Length - start);
                    if (body.Length + 2 + length > MaximumBody) Flush(continues: true);
                    length = Math.Min(length, MaximumBody - 2 - (int)body.Length);
                    Component(start + length < text.Length ? (byte)1 : (byte)0, text, start, length);
                    start += length;
                }
            }
            Flush(continues: false);
        }

        private static byte[] RockRidgeExtension() {
            byte[] id = Encoding.ASCII.GetBytes("IEEE_P1282");
            byte[] description = Encoding.ASCII.GetBytes("POSIX FILE SYSTEM SEMANTICS");
            byte[] source = Encoding.ASCII.GetBytes("IEEE P1282");
            byte[] bytes = Field("ER", 8 + id.Length + description.Length + source.Length);
            bytes[4] = (byte)id.Length; bytes[5] = (byte)description.Length; bytes[6] = (byte)source.Length; bytes[7] = 1;
            id.CopyTo(bytes, 8);
            description.CopyTo(bytes, 8 + id.Length);
            source.CopyTo(bytes, 8 + id.Length + description.Length);
            return bytes;
        }

        private static byte[] Field(string signature, int length) {
            var bytes = new byte[length];
            bytes[0] = (byte)signature[0]; bytes[1] = (byte)signature[1];
            bytes[2] = (byte)length; bytes[3] = 1;
            return bytes;
        }
    }
}

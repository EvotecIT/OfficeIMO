namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>Which fields a masked text structure has, in the order they are stored.</summary>
    internal sealed class LegacyPptTextPropertySchema {
        private const int TabStops = -1;
        private const int SmartTags = -2;

        /// <summary>The bits of a character run that point to its extended (PowerPoint 2000) properties.</summary>
        internal const uint ExtendedRunMask = 0x00003C00U;

        internal static readonly LegacyPptTextPropertySchema Paragraph = new("TextPFException", 0x007FFFFFU,
            Flags(0x0000000FU, 0), Field(7, 2), Field(4, 2), Field(6, 2), Field(5, 4), Field(11, 2), Field(12, 2), Field(13, 2),
            Field(14, 2), Field(8, 2), Field(10, 2), Field(15, 2), Field(20, TabStops), Field(16, 2), Flags(0x000E0000U, 17),
            Field(21, 2));

        internal static readonly LegacyPptTextPropertySchema Character = new("TextCFException", 0x00EFFFFFU,
            Flags(0x00003EB7U, 0), Field(16, 2), Field(21, 2), Field(22, 2), Field(23, 2), Field(17, 2), Field(18, 4), Field(19, 2));

        internal static readonly LegacyPptTextPropertySchema SpecialInfo = new("TextSIException", 0x00000267U,
            Field(0, 2), Field(1, 2), Field(2, 2), Field(6, 2), Field(5, 4), Field(9, SmartTags));

        internal static readonly LegacyPptTextPropertySchema Ruler = new("TextRulerAtom", 0x00001FFFU,
            Field(1, 2), Field(0, 2), Field(2, TabStops), Field(3, 2), Field(8, 2), Field(4, 2), Field(9, 2), Field(5, 2), Field(10, 2),
            Field(6, 2), Field(11, 2), Field(7, 2), Field(12, 2));

        private readonly uint _knownMasks;

        private LegacyPptTextPropertySchema(string name, uint knownMasks, params Item[] items) {
            Name = name;
            _knownMasks = knownMasks;
            Items = items;
        }

        internal string Name { get; }

        internal Item[] Items { get; }

        private static Item Flags(uint masks, int shift) => new(masks, shift, 2, isFlags: true);

        private static Item Field(int bit, int size) => new(1U << bit, 0, size, isFlags: false);

        /// <summary>Reads the mask and fields at the cursor.</summary>
        internal LegacyPptTextPropertySet Read(LegacyPptTextPropertyCursor cursor) {
            uint masks = cursor.ReadUInt32();
            if ((masks & ~_knownMasks) != 0) throw new InvalidDataException($"{Name} uses reserved mask bits.");
            var values = new byte[Items.Length][];
            for (int index = 0; index < Items.Length; index++) {
                if ((masks & Items[index].Masks) == 0) continue;
                using var value = new MemoryStream();
                int size = Items[index].Size;
                if (size == TabStops) {
                    size = checked(AppendUInt16(value, cursor.ReadUInt16()) * 4);
                } else if (size == SmartTags) {
                    ushort low = AppendUInt16(value, cursor.ReadUInt16());
                    size = checked((low | AppendUInt16(value, cursor.ReadUInt16()) << 16) * 4);
                }
                if (size < 0 || size > cursor.Remaining) throw new InvalidDataException($"{Name} is truncated.");
                for (int read = 0; read < size; read++) value.WriteByte(cursor.ReadByte());
                values[index] = value.ToArray();
            }
            return new LegacyPptTextPropertySet(this, masks, values);
        }

        private static ushort AppendUInt16(Stream target, ushort value) {
            target.WriteByte(unchecked((byte)value));
            target.WriteByte((byte)(value >> 8));
            return value;
        }

        internal readonly struct Item {
            internal Item(uint masks, int shift, int size, bool isFlags) {
                Masks = masks;
                Shift = shift;
                Size = size;
                IsFlags = isFlags;
            }

            internal uint Masks { get; }

            /// <summary>Gets how far a flag's bit in the mask lies above its bit in the value.</summary>
            internal int Shift { get; }

            internal int Size { get; }

            /// <summary>Gets whether every mask bit stands for one bit of a shared value.</summary>
            internal bool IsFlags { get; }
        }
    }

    /// <summary>
    /// The stated properties of a run, paragraph or ruler, each on its own. Changing one leaves the others as they were
    /// read, also those that the document model has no counterpart for.
    /// </summary>
    internal sealed class LegacyPptTextPropertySet {
        private readonly LegacyPptTextPropertySchema _schema;
        private readonly uint _masks;
        private readonly byte[]?[] _values;
        private byte[]? _bytes;

        internal LegacyPptTextPropertySet(LegacyPptTextPropertySchema schema, uint masks, byte[]?[] values) {
            _schema = schema;
            _masks = masks;
            _values = values;
        }

        internal static LegacyPptTextPropertySet Empty(LegacyPptTextPropertySchema schema) =>
            new(schema, 0, new byte[schema.Items.Length][]);

        internal bool IsEmpty => _masks == 0;

        /// <summary>Gets the mask and the fields as they are stored.</summary>
        internal byte[] Bytes => _bytes ??= BuildBytes();

        internal bool Matches(LegacyPptTextPropertySet other) =>
            ReferenceEquals(this, other) || Bytes.AsSpan().SequenceEqual(other.Bytes);

        internal bool Has(uint mask) => (_masks & mask) != 0;

        /// <summary>
        /// Gives these properties what changed from <paramref name="before"/> to <paramref name="after"/>, apart from the
        /// bits in <paramref name="ignored"/>.
        /// </summary>
        internal LegacyPptTextPropertySet WithChanges(LegacyPptTextPropertySet before, LegacyPptTextPropertySet after, uint ignored = 0) {
            if (before.Matches(after)) return this;
            uint changed = 0;
            for (int index = 0; index < _schema.Items.Length; index++) {
                LegacyPptTextPropertySchema.Item item = _schema.Items[index];
                for (int bit = 0; bit < 32; bit++) {
                    uint mask = 1U << bit;
                    if ((item.Masks & mask & ~ignored) != 0 && !before.ValueMatches(after, index, mask)) changed |= mask;
                }
            }
            return Take(after, changed);
        }

        /// <summary>Takes the properties in <paramref name="masks"/>, or their absence, from <paramref name="source"/>.</summary>
        internal LegacyPptTextPropertySet Take(LegacyPptTextPropertySet source, uint masks) {
            if (masks == 0) return this;
            uint result = _masks & ~masks | source._masks & masks;
            var values = (byte[]?[])_values.Clone();
            for (int index = 0; index < values.Length; index++) {
                LegacyPptTextPropertySchema.Item item = _schema.Items[index];
                if ((item.Masks & masks) == 0) continue;
                if ((result & item.Masks) == 0) {
                    values[index] = null;
                } else if (!item.IsFlags) {
                    values[index] = source._values[index];
                } else {
                    int taken = unchecked((int)((item.Masks & masks) >> item.Shift));
                    int flags = Flags(index) & ~taken | source.Flags(index) & taken;
                    values[index] = new[] { unchecked((byte)flags), unchecked((byte)(flags >> 8)) };
                }
            }
            return new LegacyPptTextPropertySet(_schema, result, values);
        }

        /// <summary>Gives the property of <paramref name="mask"/>, which is not a flag, a 16-bit value.</summary>
        internal LegacyPptTextPropertySet With(uint mask, int value) {
            var values = new byte[_schema.Items.Length][];
            values[Array.FindIndex(_schema.Items, item => item.Masks == mask)] = new[] { unchecked((byte)value), unchecked((byte)(value >> 8)) };
            return Take(new LegacyPptTextPropertySet(_schema, mask, values), mask);
        }

        /// <summary>Gets the 16-bit value of a property that is not a flag, or null when it is not stated.</summary>
        internal int? Value(uint mask) {
            if ((_masks & mask) == 0) return null;
            byte[] value = _values[Array.FindIndex(_schema.Items, item => item.Masks == mask)]!;
            return value[0] | value[1] << 8;
        }

        private bool ValueMatches(LegacyPptTextPropertySet other, int index, uint mask) {
            if ((_masks & mask) != (other._masks & mask)) return false;
            if ((_masks & mask) == 0) return true;
            LegacyPptTextPropertySchema.Item item = _schema.Items[index];
            return item.IsFlags
                ? ((Flags(index) ^ other.Flags(index)) & unchecked((int)(mask >> item.Shift))) == 0
                : _values[index].AsSpan().SequenceEqual(other._values[index]);
        }

        private int Flags(int index) => _values[index] is { } value ? value[0] | value[1] << 8 : 0;

        private byte[] BuildBytes() {
            using var result = new MemoryStream();
            for (int shift = 0; shift < 32; shift += 8) result.WriteByte(unchecked((byte)(_masks >> shift)));
            foreach (byte[]? value in _values) {
                if (value != null) result.Write(value, 0, value.Length);
            }
            return result.ToArray();
        }
    }
}

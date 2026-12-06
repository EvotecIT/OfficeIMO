namespace OfficeIMO.Email;

public static partial class FastTransferMessageReader {
    private sealed partial class Parser {
        private const ushort ServerId = 0x00FB;
        private static readonly Encoding StrictUnicode = new UnicodeEncoding(false, false, true);

        static Parser() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        private MapiProperty ReadProperty() {
            TakeEntry();
            ushort id = (ushort)(_tag >> 16);
            ushort wireType = (ushort)_tag;
            MapiNamedProperty? name = id >= 0x8000 ? ReadNamedProperty() : null;
            var type = (MapiPropertyType)wireType;
            object? value;
            if ((wireType & 0x8000) != 0) {
                // A code-page-tagged string can use a different code page from the rest of the message.
                // Keep its text in a Unicode PST property to avoid re-encoding it under the message code page.
                value = ReadString(ReadBytes(ReadLength()), wireType & 0x7FFF);
                type = MapiPropertyType.Unicode;
            } else if ((wireType & 0x1000) != 0) {
                Require(Enum.IsDefined(typeof(MapiPropertyType), type), "Unsupported FastTransfer multi-value type.");
                var baseType = (MapiPropertyType)(wireType & ~0x1000);
                uint count = ReadUInt32();
                Require(count <= _remainingMultiValueElements && count <= _remainingBytes / 2,
                    "The FastTransfer multi-value count exceeds the configured or available size.");
                _remainingMultiValueElements -= (int)count;
                var values = new object?[(int)count];
                for (int i = 0; i < values.Length; i++) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    values[i] = ReadScalar(baseType);
                }
                value = values;
            } else {
                value = ReadScalar(type);
            }

            NextTag();
            return new MapiProperty(id, type, value, name: name);
        }

        private MapiNamedProperty ReadNamedProperty() {
            var set = new Guid(ReadBytes(16));
            Reserve(1);
            byte kind = _input.ReadByte();
            if (kind == 0) return new MapiNamedProperty(set, ReadUInt32());
            Require(kind == 1, "Invalid FastTransfer named-property kind.");

            using var name = new MemoryStream();
            while (true) {
                _cancellationToken.ThrowIfCancellationRequested();
                Reserve(2);
                ushort codeUnit = _input.ReadUInt16();
                if (codeUnit == 0) break;
                Require(name.Length + 2 <= _options.MaxValueBytes, "The FastTransfer property name limit was exceeded.");
                name.WriteByte((byte)codeUnit);
                name.WriteByte((byte)(codeUnit >> 8));
            }
            return new MapiNamedProperty(set, StrictUnicode.GetString(name.ToArray()));
        }

        private object? ReadScalar(MapiPropertyType type) {
            // MS-OXCFXICS 2.2.4.1 uses little-endian sizes and two-byte Boolean values.
            switch (type) {
                case MapiPropertyType.Null: return null;
                case MapiPropertyType.Integer16: Reserve(2); return _input.ReadInt16();
                case MapiPropertyType.Integer32:
                case MapiPropertyType.ErrorCode: Reserve(4); return _input.ReadInt32();
                case MapiPropertyType.Floating32: Reserve(4); return _input.ReadSingle();
                case MapiPropertyType.Floating64:
                case MapiPropertyType.FloatingTime: Reserve(8); return _input.ReadDouble();
                case MapiPropertyType.Currency: Reserve(8); return _input.ReadInt64() / 10000m;
                case MapiPropertyType.Integer64: Reserve(8); return _input.ReadInt64();
                case MapiPropertyType.Boolean:
                    Reserve(2);
                    ushort boolean = _input.ReadUInt16();
                    Require(boolean <= 1, "Invalid FastTransfer Boolean value.");
                    return boolean != 0;
                case MapiPropertyType.Time:
                    Reserve(8);
                    long fileTime = _input.ReadInt64();
                    try {
                        return new DateTimeOffset(DateTime.FromFileTimeUtc(fileTime));
                    } catch (ArgumentOutOfRangeException) {
                        return fileTime;
                    }
                case MapiPropertyType.Guid: return new Guid(ReadBytes(16));
                case MapiPropertyType.Unicode: return ReadString(ReadBytes(ReadLength()), 1200);
                case MapiPropertyType.String8:
                case MapiPropertyType.Binary:
                case MapiPropertyType.Object: return ReadBytes(ReadLength());
                case (MapiPropertyType)ServerId:
                    Reserve(2);
                    return ReadBytes(CheckValueLength(_input.ReadUInt16()));
                default:
                    throw new InvalidDataException($"Unsupported FastTransfer property type 0x{(ushort)type:X4}.");
            }
        }

        private int ReadLength() => CheckValueLength(ReadUInt32());

        private int CheckValueLength(uint length) {
            Require(length <= _options.MaxValueBytes, "The FastTransfer property byte limit was exceeded.");
            return (int)length;
        }

        private byte[] ReadBytes(int count) {
            _cancellationToken.ThrowIfCancellationRequested();
            Reserve(count);
            if (_input.BaseStream.CanSeek && count > _input.BaseStream.Length - _input.BaseStream.Position) {
                throw new EndOfStreamException();
            }
            byte[] data = _input.ReadBytes(count);
            if (data.Length != count) throw new EndOfStreamException();
            return data;
        }

        private static void DecodeString8(IEnumerable<MapiProperty> properties, int codePage) {
            foreach (MapiProperty property in properties) {
                if (property.PropertyType == MapiPropertyType.String8 && property.Value is byte[] data) {
                    property.Value = ReadString(data, codePage);
                    property.RawData = data;
                } else if (property.PropertyType == MapiPropertyType.MultipleString8 && property.Value is object?[] values) {
                    property.Value = values.Cast<byte[]>().Select(value => ReadString(value, codePage)).ToArray();
                }
            }
        }

        private static string ReadString(byte[] data, int codePage) {
            Encoding encoding;
            try {
                encoding = codePage == 1200 ? StrictUnicode :
                    Encoding.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
            } catch (Exception exception) when (exception is ArgumentException or NotSupportedException) {
                throw new InvalidDataException($"Unsupported FastTransfer string code page {codePage}.", exception);
            }

            int length = data.Length;
            if (codePage is 1200 or 1201) {
                if (length >= 2 && data[length - 2] == 0 && data[length - 1] == 0) length -= 2;
            } else if (length > 0 && data[length - 1] == 0) {
                length--;
            }
            return encoding.GetString(data, 0, length);
        }
    }
}

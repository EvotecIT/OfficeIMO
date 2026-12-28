using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

internal static class MsgValueWriter {
    internal static bool IsVariable(MapiPropertyType type) {
        return type == MapiPropertyType.String8 || type == MapiPropertyType.Unicode ||
            type == MapiPropertyType.Binary || type == MapiPropertyType.Guid || type == MapiPropertyType.Object;
    }

    internal static bool IsMultiple(MapiPropertyType type) => (((ushort)type) & 0x1000) != 0;

    internal static byte[] EncodeScalar(MapiProperty property, int string8CodePage = 1252) {
        if (property.RawData != null && (property.Value == null || property.PropertyType == MapiPropertyType.String8)) {
            return (byte[])property.RawData.Clone();
        }
        object? value = property.Value;
        switch (property.PropertyType) {
            case MapiPropertyType.Unspecified:
            case MapiPropertyType.Null:
            case MapiPropertyType.Object:
                return Array.Empty<byte>();
            case MapiPropertyType.Integer16:
                return EncodeInt16(Convert.ToInt16(value, CultureInfo.InvariantCulture));
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
                return EncodeInt32(Convert.ToInt32(value, CultureInfo.InvariantCulture));
            case MapiPropertyType.Floating32:
                return EncodeSingle(OfficeIMO.Core.Internal.OfficeRoundTripText.ToSingle(value, CultureInfo.InvariantCulture));
            case MapiPropertyType.Floating64:
                return EncodeDouble(OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(value, CultureInfo.InvariantCulture));
            case MapiPropertyType.Currency:
                return EncodeInt64(decimal.ToInt64(OfficeDecimalConversion.FromObject(value, CultureInfo.InvariantCulture) * 10000m));
            case MapiPropertyType.FloatingTime:
                // FastTransfer and PST readers keep PT_APPTIME as its OLE automation date.
                return EncodeDouble(value is double oleDate ? oleDate : ConvertDateTime(value).ToOADate());
            case MapiPropertyType.Boolean:
                return EncodeInt16(Convert.ToBoolean(value, CultureInfo.InvariantCulture) ? (short)1 : (short)0);
            case MapiPropertyType.Integer64:
                return EncodeInt64(Convert.ToInt64(value, CultureInfo.InvariantCulture));
            case MapiPropertyType.String8:
                return EncodeString8(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
                    string8CodePage);
            case MapiPropertyType.Unicode:
                return Encoding.Unicode.GetBytes(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
            case MapiPropertyType.Time:
                return EncodeInt64(ToFileTime(value));
            case MapiPropertyType.Guid:
                return value is Guid guid ? guid.ToByteArray() : Guid.Parse(Convert.ToString(value, CultureInfo.InvariantCulture)!).ToByteArray();
            case MapiPropertyType.Binary:
                return value is byte[] bytes ? (byte[])bytes.Clone() : Array.Empty<byte>();
            default:
                return property.RawData == null ? Array.Empty<byte>() : (byte[])property.RawData.Clone();
        }
    }

    /// <summary>Encodes PT_STRING8 text with the code page declared by the owning MSG or TNEF artifact.</summary>
    internal static byte[] EncodeString8(string value, int codePage) {
        return MapiStringEncodingContext.GetStrictEncoding(codePage).GetBytes(value);
    }

    internal static byte[] EncodeString8WithReplacement(string value, int codePage) {
        Encoding encoding = OfficeCodePages.GetEncoding(codePage,
            EncoderFallback.ReplacementFallback, DecoderFallback.ReplacementFallback);
        return encoding.GetBytes(value);
    }

    internal static object[] GetMultipleValues(MapiProperty property) {
        if (property.Value is object[] values) return values;
        if (property.Value is System.Collections.IEnumerable enumerable && !(property.Value is string) && !(property.Value is byte[])) {
            var result = new List<object>();
            foreach (object? item in enumerable) result.Add(item ?? string.Empty);
            return result.ToArray();
        }
        return Array.Empty<object>();
    }

    internal static MapiPropertyType GetMultipleItemType(MapiPropertyType type) => (MapiPropertyType)((ushort)type & 0x0fff);

    /// <summary>Writes a fixed-size value to the eight zeroed bytes at <paramref name="offset"/>.</summary>
    internal static void WriteFixedValue(MapiProperty property, byte[] destination, int offset) {
        if (property.PropertyType == MapiPropertyType.Integer32 && property.Value is int number) {
            EmailBinary.WriteUInt32(destination, offset, unchecked((uint)number));
        } else if (property.PropertyType == MapiPropertyType.Boolean && property.Value is bool flag) {
            EmailBinary.WriteUInt16(destination, offset, flag ? (ushort)1 : (ushort)0);
        } else if (property.PropertyType == MapiPropertyType.Time && property.Value != null) {
            EmailBinary.WriteUInt64(destination, offset, unchecked((ulong)ToFileTime(property.Value)));
        } else {
            byte[] value = EncodeScalar(property);
            Buffer.BlockCopy(value, 0, destination, offset, Math.Min(8, value.Length));
        }
    }

    private static long ToFileTime(object? value) => EmailFileTime.FromUtc(ConvertDateTime(value).ToUniversalTime());

    private static DateTime ConvertDateTime(object? value) {
        if (value is DateTimeOffset offset) return offset.UtcDateTime;
        if (value is DateTime date) return date.Kind == DateTimeKind.Utc ? date : date.ToUniversalTime();
        throw new ArgumentException("A MAPI time property requires DateTime or DateTimeOffset.");
    }

    private static byte[] EncodeInt16(short value) {
        byte[] bytes = new byte[2];
        EmailBinary.WriteUInt16(bytes, 0, unchecked((ushort)value));
        return bytes;
    }

    private static byte[] EncodeInt32(int value) {
        byte[] bytes = new byte[4];
        EmailBinary.WriteUInt32(bytes, 0, unchecked((uint)value));
        return bytes;
    }

    private static byte[] EncodeInt64(long value) {
        byte[] bytes = new byte[8];
        EmailBinary.WriteUInt64(bytes, 0, unchecked((ulong)value));
        return bytes;
    }

    private static byte[] EncodeSingle(float value) {
        byte[] bytes = BitConverter.GetBytes(value);
        if (!BitConverter.IsLittleEndian) Array.Reverse(bytes);
        return bytes;
    }

    private static byte[] EncodeDouble(double value) {
        byte[] bytes = BitConverter.GetBytes(value);
        if (!BitConverter.IsLittleEndian) Array.Reverse(bytes);
        return bytes;
    }

}

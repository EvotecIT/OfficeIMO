using System.Data.Common;
using System.Globalization;
using System.Numerics;

namespace OfficeIMO.Data.Parquet;

internal static class Values {
    /// <summary>Reads a big-endian two's-complement integer, as Parquet stores decimals.</summary>
    internal static BigInteger BigEndianInteger(byte[] bytes) {
        var littleEndian = (byte[])bytes.Clone();
        Array.Reverse(littleEndian);
        return new BigInteger(littleEndian);
    }

    private static readonly DateTime Epoch = new(1970, 1, 1);

#if NET10_0_OR_GREATER
    [return: System.Diagnostics.CodeAnalysis.DynamicallyAccessedMembers(
        System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicProperties |
        System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicFields)]
#endif
    internal static Type ClrType(ParquetField field, bool temporalAsInteger) => field.IsRepeated ? typeof(IReadOnlyList<object>)
        : IsWideTimestamp(field) ? typeof(BigInteger)
        : temporalAsInteger && IsTemporalInteger(field) ? field.Physical == 1 ? typeof(int) : typeof(long)
        : field.Type switch {
        ParquetType.Boolean => typeof(bool),
        ParquetType.Int8 => typeof(sbyte), ParquetType.Int16 => typeof(short), ParquetType.Int32 => typeof(int),
        ParquetType.Int64 or ParquetType.TimeNanos or ParquetType.TimestampNanos => typeof(long),
        ParquetType.UInt8 => typeof(byte), ParquetType.UInt16 => typeof(ushort), ParquetType.UInt32 => typeof(uint), ParquetType.UInt64 => typeof(ulong),
        ParquetType.Single => typeof(float), ParquetType.Double => typeof(double), ParquetType.String => typeof(string),
        ParquetType.Binary or ParquetType.FixedBinary => typeof(byte[]),
        ParquetType.Date or ParquetType.TimestampMillis or ParquetType.TimestampMicros => typeof(DateTime),
        ParquetType.TimeMillis or ParquetType.TimeMicros => typeof(TimeSpan), ParquetType.Uuid => typeof(Guid),
        ParquetType.Decimal => IsWideDecimal(field) ? typeof(ParquetDecimal) : typeof(decimal),
        ParquetType.List => typeof(IReadOnlyList<object>),
        ParquetType.Map => typeof(IReadOnlyList<KeyValuePair<object, object?>>),
        ParquetType.Struct => typeof(IReadOnlyDictionary<string, object>),
        _ => throw new NotSupportedException()
    };

    /// <summary>Infers a field per source column. Decimals take the precision and scale the source reports, up to 38 digits.</summary>
    internal static ParquetField[] Infer(DbDataReader source) {
        var fields = new ParquetField[source.FieldCount];
        System.Data.DataRowCollection? columns = null;
        for (int i = 0; i < fields.Length; i++) {
            fields[i] = Infer(source.GetName(i), source.GetFieldType(i));
            if (fields[i].Type != ParquetType.Decimal) continue;
            columns ??= ReadSchemaTable(source)?.Rows;
            if (columns == null || columns.Count != fields.Length) continue;
            // Providers mark an unlimited number with a missing, zero or impossible precision or scale.
            if (Number(columns[i], SchemaTableColumn.NumericPrecision) is int precision and > 0 and <= 38
                && Number(columns[i], SchemaTableColumn.NumericScale) is int scale and >= 0 && scale <= precision)
                fields[i] = ParquetField.Primitive(fields[i].Name, ParquetType.Decimal, precision: precision, scale: scale);
        }
        return fields;
    }

    private static System.Data.DataTable? ReadSchemaTable(DbDataReader source) {
        try {
            return source.GetSchemaTable();
        } catch (Exception ex) when (ex is NotSupportedException or NotImplementedException) {
            return null;
        }
    }

    private static int? Number(System.Data.DataRow column, string name) =>
        column.Table.Columns.Contains(name) && column[name] is short or int or byte ? System.Convert.ToInt32(column[name], CultureInfo.InvariantCulture) : null;

    internal static ParquetField Infer(string name, Type type) {
        type = Nullable.GetUnderlyingType(type) ?? type;
        if (type.IsEnum) throw new NotSupportedException($"Parquet schema inference does not support enum {type}.");
        if (type == typeof(decimal)) return ParquetField.Primitive(name, ParquetType.Decimal, precision: 57, scale: 28);
        if (type == typeof(Guid)) return ParquetField.Primitive(name, ParquetType.Uuid);
        if (type == typeof(byte[])) return ParquetField.Primitive(name, ParquetType.Binary);
        if (type == typeof(DateTime)) return ParquetField.Primitive(name, ParquetType.TimestampMicros);
        if (type == typeof(DateTimeOffset)) return ParquetField.Primitive(name, ParquetType.TimestampMicros, adjustedToUtc: true);
        if (type == typeof(TimeSpan)) return ParquetField.Primitive(name, ParquetType.TimeMicros);
#if NET10_0_OR_GREATER
        if (type == typeof(DateOnly)) return ParquetField.Primitive(name, ParquetType.Date);
        if (type == typeof(TimeOnly)) return ParquetField.Primitive(name, ParquetType.TimeMicros);
#endif
        var parquet = System.Type.GetTypeCode(type) switch {
            TypeCode.Boolean => ParquetType.Boolean,
            TypeCode.SByte => ParquetType.Int8, TypeCode.Int16 => ParquetType.Int16, TypeCode.Int32 => ParquetType.Int32,
            TypeCode.Int64 => ParquetType.Int64, TypeCode.Byte => ParquetType.UInt8, TypeCode.UInt16 => ParquetType.UInt16,
            TypeCode.UInt32 => ParquetType.UInt32, TypeCode.UInt64 => ParquetType.UInt64, TypeCode.Single => ParquetType.Single,
            TypeCode.Double => ParquetType.Double, TypeCode.String => ParquetType.String,
            _ => throw new NotSupportedException($"Parquet schema inference does not support {type}. Supply an explicit schema.")
        };
        return ParquetField.Primitive(name, parquet);
    }

    /// <summary>Whether a decimal field declares more digits than <see cref="decimal"/> holds in every case.</summary>
    private static bool IsWideDecimal(ParquetField field) => field.Precision > 28;

    /// <summary>Converts a wide decimal exactly, or throws <see cref="OverflowException"/>.</summary>
    internal static decimal ToDecimal(ParquetDecimal value) => ToDecimal(value.UnscaledValue, value.Scale);

    private static decimal ToDecimal(BigInteger number, int scale) {
        // Digits past what a decimal holds may only be zeros at the end of the fraction.
        while (scale > 28 || (scale > 0 && BigInteger.Abs(number) > MaximumCoefficient)) {
            number = BigInteger.DivRem(number, 10, out BigInteger rest);
            if (!rest.IsZero) throw new OverflowException("The decimal has more digits than System.Decimal holds.");
            scale--;
        }

#if NET10_0_OR_GREATER
        Span<int> bits = stackalloc int[4];
        decimal.GetBits((decimal)number, bits);
#else
        int[] bits = decimal.GetBits((decimal)number);
#endif
        // The division drops the zeros that only pad the fraction to the field's scale.
        return new decimal(bits[0], bits[1], bits[2], number.Sign < 0, (byte)scale) / 1.0000000000000000000000000000m;
    }

    private static readonly BigInteger MaximumCoefficient = new(decimal.MaxValue);

    private static bool IsTemporalInteger(ParquetField field) =>
        field.Type is >= ParquetType.Date and <= ParquetType.TimestampNanos && field.Physical is 1 or 2;

    internal static bool IsWideTimestamp(ParquetField field) =>
        field.Physical == 7 && field.Type is >= ParquetType.TimestampMillis and <= ParquetType.TimestampNanos;

    internal static object FromPhysical(ParquetField field, object value, bool temporalAsInteger) {
        if (temporalAsInteger && IsTemporalInteger(field)) return value;
        if (IsWideTimestamp(field)) return new BigInteger((byte[])value);
        if (field.Physical == 3) {
            var bytes = (byte[])value;
            using var stream = Wire.View(bytes, 0, bytes.Length);
            long nanos = (long)Wire.ReadUInt(stream, 8);
            long day = (long)Wire.ReadUInt(stream, 4) - 2440588;
            return DateTime.SpecifyKind(Epoch.AddTicks(checked(day * TimeSpan.TicksPerDay + nanos / 100)), DateTimeKind.Utc);
        }
        if (field.Type == ParquetType.Decimal) {
            BigInteger integer = value switch {
                int n => new BigInteger(n), long n => new BigInteger(n), byte[] b => BigEndianInteger(b),
                _ => throw Wire.Invalid("Invalid decimal physical value.")
            };
            return IsWideDecimal(field) ? new ParquetDecimal(integer, field.Scale) : ToDecimal(integer, field.Scale);
        }
        return field.Type switch {
            ParquetType.Int8 => checked((sbyte)(int)value),
            ParquetType.Int16 => checked((short)(int)value),
            ParquetType.UInt8 => checked((byte)(int)value),
            ParquetType.UInt16 => checked((ushort)(int)value),
            ParquetType.UInt32 => unchecked((uint)(int)value),
            ParquetType.UInt64 => unchecked((ulong)(long)value),
            ParquetType.Date => Epoch.AddDays((int)value),
            ParquetType.TimeMillis => TimeSpan.FromTicks((long)(int)value * TimeSpan.TicksPerMillisecond),
            ParquetType.TimeMicros => TimeSpan.FromTicks(checked((long)value * 10)),
            ParquetType.TimestampMillis => Timestamp(field, checked((long)value * TimeSpan.TicksPerMillisecond)),
            ParquetType.TimestampMicros => Timestamp(field, checked((long)value * 10)),
            ParquetType.String => Wire.Text((byte[])value),
            ParquetType.Binary or ParquetType.FixedBinary => ((byte[])value).Clone(),
            ParquetType.Uuid => new Guid(GuidBytes((byte[])value)),
            _ => value
        };
    }

    internal static object ToPhysical(ParquetField field, object value) {
        if (IsTemporalInteger(field) && (field.Physical == 1 ? value is int : value is long)) return value;
        if (IsWideTimestamp(field)) {
            var number = (BigInteger)value;
            var bytes = number.ToByteArray();
            if (bytes.Length > 12) throw new ArgumentOutOfRangeException(nameof(value), "Timestamp exceeds the 96-bit carrier.");
            var fixedBytes = new byte[12];
            if (number.Sign < 0)
                for (int i = bytes.Length; i < fixedBytes.Length; i++) fixedBytes[i] = 255;
            Buffer.BlockCopy(bytes, 0, fixedBytes, 0, bytes.Length);
            return fixedBytes;
        }
        if (field.Physical == 3) throw new NotSupportedException("Writing deprecated INT96 is unsupported.");
        return field.Type switch {
            ParquetType.Int8 => (int)(sbyte)value, ParquetType.Int16 => (int)(short)value,
            ParquetType.UInt8 => (int)(byte)value, ParquetType.UInt16 => (int)(ushort)value,
            ParquetType.UInt32 => unchecked((int)(uint)value),
            ParquetType.UInt64 => unchecked((long)(ulong)value),
            ParquetType.Decimal => EncodeDecimal(field, value),
            ParquetType.String => Wire.Utf8.GetBytes((string)value),
            ParquetType.Binary or ParquetType.FixedBinary => ((byte[])value).Clone(),
            ParquetType.Uuid => GuidBytes(((Guid)value).ToByteArray()),
            ParquetType.Date => DateDays(DateValue(value)),
            ParquetType.TimeMillis => (int)(TimeTicks(value) / TimeSpan.TicksPerMillisecond),
            ParquetType.TimeMicros => TimeTicks(value) / 10,
            ParquetType.TimestampMillis or ParquetType.TimestampMicros => TimestampUnits(field, value is DateTimeOffset offset ? offset.UtcDateTime : (DateTime)value),
            _ => value
        };
    }

    private static DateTime Timestamp(ParquetField field, long ticks) =>
        DateTime.SpecifyKind(Epoch.AddTicks(ticks), field.IsAdjustedToUtc ? DateTimeKind.Utc : DateTimeKind.Unspecified);

    private static DateTime DateValue(object value) {
#if NET10_0_OR_GREATER
        if (value is DateOnly date) return date.ToDateTime(TimeOnly.MinValue);
#endif
        return (DateTime)value;
    }

    internal static int DateDays(DateTime date) => checked((int)((date.Date.Ticks - Epoch.Ticks) / TimeSpan.TicksPerDay));

    /// <summary>A timestamp in the field's unit, after moving local times to UTC for UTC-adjusted fields.</summary>
    internal static long TimestampUnits(ParquetField field, DateTime date) {
        if (field.IsAdjustedToUtc && date.Kind == DateTimeKind.Local) date = date.ToUniversalTime();
        long ticks = date.Ticks - Epoch.Ticks;
        return FloorDivide(ticks, field.Type == ParquetType.TimestampMillis ? TimeSpan.TicksPerMillisecond : 10);
    }

    internal static long TimeOfDayTicks(TimeSpan time) {
        long ticks = time.Ticks;
        if (ticks < 0 || ticks >= TimeSpan.TicksPerDay) throw new ArgumentOutOfRangeException(nameof(time), "Expected a time of day.");
        return ticks;
    }

    private static long FloorDivide(long value, long divisor) => value / divisor - (value % divisor < 0 ? 1 : 0);

    private static long TimeTicks(object value) {
#if NET10_0_OR_GREATER
        if (value is TimeOnly time) return time.Ticks;
#endif
        return TimeOfDayTicks((TimeSpan)value);
    }

    private static byte[] GuidBytes(byte[] input) {
        var copy = (byte[])input.Clone();
        Array.Reverse(copy, 0, 4);
        Array.Reverse(copy, 4, 2);
        Array.Reverse(copy, 6, 2);
        return copy;
    }

    private static object EncodeDecimal(ParquetField field, object value) {
        if (value is ParquetDecimal exact) return EncodeDecimal(field, exact.UnscaledValue, exact.Scale);
        DecimalParts((decimal)value, out BigInteger number, out int scale);
        return EncodeDecimal(field, number, scale);
    }

    internal static void DecimalParts(decimal value, out BigInteger number, out int scale) {
        var bits = decimal.GetBits(value);
        number = (BigInteger)(uint)bits[0] | ((BigInteger)(uint)bits[1] << 32) | ((BigInteger)(uint)bits[2] << 64);
        if (bits[3] < 0) number = -number;
        scale = (bits[3] >> 16) & 255;
    }

    /// <summary>Rescales an unscaled decimal to the field and returns its INT32, INT64 or big-endian byte form.</summary>
    internal static object EncodeDecimal(ParquetField field, BigInteger number, int scale) {

        if (Math.Abs((long)field.Scale - scale) > 1024) throw new ArgumentException("Decimal scale difference exceeds 1024.");
        if (scale < field.Scale) number *= BigInteger.Pow(10, field.Scale - scale);
        if (scale > field.Scale) {
            number = BigInteger.DivRem(number, BigInteger.Pow(10, scale - field.Scale), out BigInteger rest);
            if (!rest.IsZero) throw new ArgumentException("Decimal value cannot be represented at the declared scale.");
        }
        if (BigInteger.Abs(number).ToString(CultureInfo.InvariantCulture).Length > field.Precision)
            throw new ArgumentException("Decimal value exceeds the declared precision.");
        if (field.Physical == 1) return (int)number;
        if (field.Physical == 2) return (long)number;
        var bytes = number.ToByteArray();
        Array.Reverse(bytes);
        if (field.Physical != 7) return bytes;
        if (bytes.Length > field.Length) throw new ArgumentException("Decimal value exceeds the declared byte width.");
        var fixedBytes = new byte[field.Length];
        if (number.Sign < 0)
            for (int i = 0; i < fixedBytes.Length - bytes.Length; i++) fixedBytes[i] = 255;
        Buffer.BlockCopy(bytes, 0, fixedBytes, fixedBytes.Length - bytes.Length, bytes.Length);
        return fixedBytes;
    }
}

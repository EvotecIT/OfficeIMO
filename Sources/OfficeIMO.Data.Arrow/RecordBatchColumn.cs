using System.Diagnostics.CodeAnalysis;
using System.Numerics;
using Apache.Arrow;
using Apache.Arrow.Arrays;
using Apache.Arrow.Types;

namespace OfficeIMO.Data.Arrow;

/// <summary>Maps one Arrow field to a CLR type and reads its cells.</summary>
internal sealed class RecordBatchColumn {
    private static readonly int UnixEpochDay = DateOnly.FromDateTime(DateTime.UnixEpoch).DayNumber;
    private readonly Func<IArrowArray, int, object> _read;

    private RecordBatchColumn(Field field,
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] Type clrType,
        Func<IArrowArray, int, object> read) {
        Name = field.Name;
        ArrowTypeName = Describe(field.DataType);
        ClrType = clrType;
        _read = read;
    }

    internal string Name { get; }

    internal string ArrowTypeName { get; }

    [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
    internal Type ClrType { get; }

    /// <summary>Maps every field, or names all the columns that have no scalar CLR type.</summary>
    internal static RecordBatchColumn[] CreateAll(Schema schema) {
        var columns = new RecordBatchColumn[schema.FieldsList.Count];
        List<string>? unsupported = null;
        for (int ordinal = 0; ordinal < columns.Length; ordinal++) {
            Field field = schema.GetFieldByIndex(ordinal);
            if (TryCreate(field) is { } column) columns[ordinal] = column;
            else (unsupported ??= []).Add($"'{field.Name}' ({Describe(field.DataType)})");
        }

        return unsupported == null ? columns : throw new NotSupportedException(
            "These Arrow columns can't be read as rows of single values: " + string.Join(", ", unsupported) +
            ". Leave them out of the batches or convert them first.");
    }

    internal object Read(IArrowArray array, int index) {
        try {
            return _read(array, index);
        } catch (Exception exception) when (exception is OverflowException or ArgumentOutOfRangeException) {
            throw new InvalidDataException(
                $"Arrow column '{Name}' has a {ArrowTypeName} value that {ClrType.Name} can't hold.", exception);
        }
    }

    private static RecordBatchColumn? TryCreate(Field field) {
        IArrowType type = field.DataType is DictionaryType dictionary ? dictionary.ValueType : field.DataType;
        return type switch {
            NullType => new(field, typeof(object), static (_, _) => DBNull.Value),
            BooleanType => new(field, typeof(bool), static (array, index) => ((BooleanArray)array).GetValue(index)!.Value),
            Int8Type => Primitive<sbyte>(field),
            UInt8Type => Primitive<byte>(field),
            Int16Type => Primitive<short>(field),
            UInt16Type => Primitive<ushort>(field),
            Int32Type => Primitive<int>(field),
            UInt32Type => Primitive<uint>(field),
            Int64Type => Primitive<long>(field),
            UInt64Type => Primitive<ulong>(field),
            HalfFloatType => new(field, typeof(float), static (array, index) => (float)((HalfFloatArray)array).GetValue(index)!.Value),
            FloatType => Primitive<float>(field),
            DoubleType => Primitive<double>(field),
            Decimal32Type decimalType => Decimal(field, decimalType.Scale),
            Decimal64Type decimalType => Decimal(field, decimalType.Scale),
            Decimal128Type decimalType => Decimal(field, decimalType.Scale),
            Decimal256Type decimalType => Decimal(field, decimalType.Scale),
            Date32Type => new(field, typeof(DateOnly), static (array, index) =>
                DateOnly.FromDayNumber(checked(UnixEpochDay + Value<int>(array, index)))),
            Date64Type => new(field, typeof(DateOnly), static (array, index) =>
                DateOnly.FromDateTime(DateTime.UnixEpoch.AddTicks(Ticks(Value<long>(array, index), TimeUnit.Millisecond)))),
            Time32Type time => new(field, typeof(TimeOnly), (array, index) => new TimeOnly(Ticks(Value<int>(array, index), time.Unit))),
            Time64Type time => new(field, typeof(TimeOnly), (array, index) => new TimeOnly(Ticks(Value<long>(array, index), time.Unit))),
            DurationType duration => new(field, typeof(TimeSpan), (array, index) =>
                new TimeSpan(Ticks(Value<long>(array, index), duration.Unit))),
            TimestampType timestamp when string.IsNullOrEmpty(timestamp.Timezone) => new(field, typeof(DateTime), (array, index) =>
                DateTime.SpecifyKind(DateTime.UnixEpoch.AddTicks(Ticks(Value<long>(array, index), timestamp.Unit)), DateTimeKind.Unspecified)),
            TimestampType timestamp => new(field, typeof(DateTimeOffset), (array, index) =>
                DateTimeOffset.UnixEpoch.AddTicks(Ticks(Value<long>(array, index), timestamp.Unit))),
            StringType => new(field, typeof(string), static (array, index) => ((StringArray)array).GetString(index)),
            LargeStringType => new(field, typeof(string), static (array, index) => ((LargeStringArray)array).GetString(index)),
            StringViewType => new(field, typeof(string), static (array, index) => ((StringViewArray)array).GetString(index)),
            BinaryType => new(field, typeof(byte[]), static (array, index) => ((BinaryArray)array).GetBytes(index).ToArray()),
            LargeBinaryType => new(field, typeof(byte[]), static (array, index) => ((LargeBinaryArray)array).GetBytes(index).ToArray()),
            BinaryViewType => new(field, typeof(byte[]), static (array, index) => ((BinaryViewArray)array).GetBytes(index).ToArray()),
            GuidType => new(field, typeof(Guid), static (array, index) => ((GuidArray)array).GetGuid(index)!.Value),
            FixedSizeBinaryType => new(field, typeof(byte[]), static (array, index) => FixedBytes(array, index).ToArray()),
            _ => null
        };
    }

    private static RecordBatchColumn Primitive<
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(Field field)
        where T : struct, IEquatable<T> => new(field, typeof(T), static (array, index) => Value<T>(array, index));

    private static RecordBatchColumn Decimal(Field field, int scale) =>
        new(field, typeof(decimal), (array, index) => ArrowDecimalValue.ToDecimalExact(FixedBytes(array, index), scale));

    private static T Value<T>(IArrowArray array, int index) where T : struct, IEquatable<T> =>
        ((PrimitiveArray<T>)array).Values[index];

    // A fixed-size field may be backed by an extension array, as the Guid columns of ReadArrowBatches are.
    private static ReadOnlySpan<byte> FixedBytes(IArrowArray array, int index) =>
        ((FixedSizeBinaryArray)(array is ExtensionArray extension ? extension.Storage : array)).GetBytes(index);

    /// <summary>Converts to CLR ticks. Nanoseconds below one tick are dropped towards the earlier value.</summary>
    private static long Ticks(long value, TimeUnit unit) => unit switch {
        TimeUnit.Second => checked(value * TimeSpan.TicksPerSecond),
        TimeUnit.Millisecond => checked(value * TimeSpan.TicksPerMillisecond),
        TimeUnit.Microsecond => checked(value * TimeSpan.TicksPerMicrosecond),
        _ => value >= 0 ? value / TimeSpan.NanosecondsPerTick : (value - (TimeSpan.NanosecondsPerTick - 1)) / TimeSpan.NanosecondsPerTick
    };

    internal static int ReadDictionaryIndex(IArrowArray indices, int row) => indices switch {
        Int8Array array => array.Values[row],
        UInt8Array array => array.Values[row],
        Int16Array array => array.Values[row],
        UInt16Array array => array.Values[row],
        Int32Array array => array.Values[row],
        UInt32Array array => checked((int)array.Values[row]),
        Int64Array array => checked((int)array.Values[row]),
        UInt64Array array => checked((int)array.Values[row]),
        _ => throw new InvalidDataException($"Arrow dictionary indices can't be {Describe(indices.Data.DataType)}.")
    };

    /// <summary>Names a type with everything that decides how its values are read, so equal names mean equal types.</summary>
    internal static string Describe(IArrowType type) => type switch {
        TimestampType timestamp when string.IsNullOrEmpty(timestamp.Timezone) => $"timestamp[{timestamp.Unit}]",
        TimestampType timestamp => $"timestamp[{timestamp.Unit}, {timestamp.Timezone}]",
        Time32Type time => $"time32[{time.Unit}]",
        Time64Type time => $"time64[{time.Unit}]",
        DurationType duration => $"duration[{duration.Unit}]",
        Decimal32Type value => $"decimal32({value.Precision}, {value.Scale})",
        Decimal64Type value => $"decimal64({value.Precision}, {value.Scale})",
        Decimal128Type value => $"decimal128({value.Precision}, {value.Scale})",
        Decimal256Type value => $"decimal256({value.Precision}, {value.Scale})",
        FixedSizeBinaryType value => $"fixed_size_binary[{value.ByteWidth}]",
        DictionaryType dictionary => $"dictionary<{Describe(dictionary.IndexType)}, {Describe(dictionary.ValueType)}>",
        ExtensionType extension => extension.Name,
        _ => type.Name
    };
}

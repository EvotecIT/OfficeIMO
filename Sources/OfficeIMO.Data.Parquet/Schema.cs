namespace OfficeIMO.Data.Parquet;

internal sealed class SchemaNode {
    internal readonly ParquetField Field;
    internal readonly int Definition;
    internal readonly int Repetition;
    internal readonly string[] Path;
    internal readonly SchemaNode[] Children;
    internal readonly SchemaNode[] Leaves;
    internal int LeafIndex { get; }

    internal SchemaNode(ParquetField field, int definition, int repetition, string[] parent, List<SchemaNode> leaves) {
        if (parent.Length >= 32) throw Wire.Invalid("Schema nesting exceeds 32 levels.");
        Field = field;
        Definition = definition + (field.Repetition == 0 ? 0 : 1);
        Repetition = repetition + (field.IsRepeated ? 1 : 0);
        Path = parent.Concat(new[] { field.Name }).ToArray();
        Children = field.Children.Select(child => new SchemaNode(child, Definition, Repetition, Path, leaves)).ToArray();
        if (Children.Length == 0) {
            LeafIndex = leaves.Count;
            leaves.Add(this);
            Leaves = new[] { this };
        } else {
            LeafIndex = -1;
            Leaves = Children.SelectMany(child => child.Leaves).ToArray();
        }
    }
}

internal static class Schema {
    internal static ParquetField[] Read(Compact[] fields) {
        if (fields.Length == 0 || fields[0].Has(1)) throw Wire.Invalid("Missing schema root.");
        int index = 1;
        var roots = ReadChildren(fields, ref index, fields[0].Int(5), 0, false);
        if (index != fields.Length) throw Wire.Invalid("The schema has unreferenced fields.");
        return roots;
    }

    private static ParquetField[] ReadChildren(Compact[] fields, ref int index, int count, int depth, bool parentMap) {
        if (depth >= 32 || count <= 0 || count > fields.Length - index) throw Wire.Invalid("Invalid schema group.");
        var children = new ParquetField[count];
        var names = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < count; i++) {
            Compact item = fields[index++];
            string name = item.String(4);
            if (name.Length == 0 || !names.Add(name)) throw Wire.Invalid("Missing or duplicate schema name.");
            int repetition = item.Int(3);
            int physical = item.Int(1, -1);
            if (repetition < 0 || repetition > 2 || physical < -1 || physical > 7)
                throw Wire.Invalid("Invalid schema type or repetition.");
            int converted = item.Int(6, -1);
            bool map = item.Has(10) ? item.Structure(10).FirstId == 2 : converted == 1 || converted == 2 && !parentMap;
            var nested = physical < 0 ? ReadChildren(fields, ref index, item.Int(5), depth + 1, map) : Array.Empty<ParquetField>();
            children[i] = ReadField(item, name, physical, repetition, nested, converted, map);
        }
        return children;
    }

    private static ParquetField ReadField(Compact item, string name, int physical, int repetition, ParquetField[] children, int converted, bool map) {
        int length = item.Int(2, 0);
        int precision = item.Int(8, 0);
        int scale = item.Int(7, 0);
        bool utc = false;
        ParquetType type;
        if (item.Has(10)) {
            var logical = item.Structure(10);
            int id = logical.FirstId;
            var parameters = logical.Structure(id);
            type = id switch {
                1 or 4 or 12 => ParquetType.String,
                2 => ParquetType.Map,
                3 => ParquetType.List,
                5 => ParquetType.Decimal,
                6 => ParquetType.Date,
                7 => Temporal(parameters, ParquetType.TimeMillis, out utc),
                8 => Temporal(parameters, ParquetType.TimestampMillis, out utc),
                10 => IntegerType(parameters.Int(1), parameters.Boolean(2)),
                14 => ParquetType.Uuid,
                _ => LegacyType(converted, physical, out utc)
            };
            if (id == 5) {
                scale = parameters.Int(1);
                precision = parameters.Int(2);
            }
        } else {
            type = map ? ParquetType.Map : LegacyType(converted, physical, out utc);
        }
        if (physical == 7 && length <= 0 || type == ParquetType.Uuid && (physical != 7 || length != 16)
            || type == ParquetType.Decimal && (precision <= 0 || precision > ParquetField.MaximumDecimalPrecision || scale < 0 || scale > precision))
            throw Wire.Invalid("Invalid length or decimal annotation.");
        bool compatible = type switch {
            ParquetType.Struct or ParquetType.List or ParquetType.Map => physical == -1,
            ParquetType.Boolean => physical == 0,
            ParquetType.Int8 or ParquetType.Int16 or ParquetType.Int32 or ParquetType.UInt8 or ParquetType.UInt16
                or ParquetType.UInt32 or ParquetType.Date or ParquetType.TimeMillis => physical == 1,
            ParquetType.Int64 or ParquetType.UInt64 or ParquetType.TimeMicros or ParquetType.TimeNanos
                => physical == 2,
            ParquetType.TimestampMillis or ParquetType.TimestampNanos => physical == 2 || physical == 7 && length == 12,
            ParquetType.TimestampMicros => physical is 2 or 3 || physical == 7 && length == 12,
            ParquetType.Single => physical == 4,
            ParquetType.Double => physical == 5,
            ParquetType.String or ParquetType.Binary => physical == 6,
            ParquetType.FixedBinary or ParquetType.Uuid => physical == 7,
            ParquetType.Decimal => physical is 1 or 2 or 6 or 7,
            _ => false
        };
        if (!compatible) throw Wire.Invalid($"Schema annotation {type} does not match physical type {physical}.");
        return new ParquetField(name, type, repetition, physical, length, precision, scale, utc, children);
    }

    private static ParquetType Temporal(Compact parameters, ParquetType first, out bool utc) {
        utc = parameters.Boolean(1);
        int unit = parameters.Structure(2).FirstId;
        if (unit < 1 || unit > 3) throw new NotSupportedException($"Parquet temporal unit {unit} is unsupported.");
        return first + (unit - 1);
    }

    private static ParquetType IntegerType(int bits, bool signed) {
        int index = bits switch { 8 => 0, 16 => 1, 32 => 2, 64 => 3, _ => throw Wire.Invalid("Invalid integer width.") };
        return (signed ? ParquetType.Int8 : ParquetType.UInt8) + index;
    }

    private static ParquetType LegacyType(int converted, int physical, out bool utc) {
        utc = converted >= 7 && converted <= 10 || physical == 3;
        return converted switch {
            0 or 4 or 19 => ParquetType.String,
            1 => ParquetType.Map,
            3 => ParquetType.List,
            5 => ParquetType.Decimal,
            6 => ParquetType.Date,
            7 => ParquetType.TimeMillis,
            8 => ParquetType.TimeMicros,
            9 => ParquetType.TimestampMillis,
            10 => ParquetType.TimestampMicros,
            >= 11 and <= 14 => ParquetType.UInt8 + (converted - 11),
            >= 15 and <= 18 => ParquetType.Int8 + (converted - 15),
            _ => physical switch {
                -1 => ParquetType.Struct, 0 => ParquetType.Boolean, 1 => ParquetType.Int32,
                2 => ParquetType.Int64, 3 => ParquetType.TimestampMicros, 4 => ParquetType.Single,
                5 => ParquetType.Double, 6 => ParquetType.Binary, 7 => ParquetType.FixedBinary,
                _ => throw Wire.Invalid("Unknown physical type.")
            }
        };
    }

    internal static IEnumerable<Compact> Encode(ParquetField field) {
        var item = new Compact().Put(3, field.Repetition).Put(4, field.Name);
        if (field.Physical < 0) item.Put(5, field.Children.Count);
        else item.Put(1, field.Physical);
        if (field.Physical == 7) item.Put(2, field.Length);

        var parameters = new Compact();
        int logical = 0, converted = -1;
        switch (field.Type) {
            case ParquetType.String: logical = 1; converted = 0; break;
            case ParquetType.Map: logical = 2; converted = 1; break;
            case ParquetType.List: logical = 3; converted = 3; break;
            case ParquetType.Decimal:
                logical = 5; converted = 5;
                item.Put(7, field.Scale).Put(8, field.Precision);
                parameters.Put(1, field.Scale).Put(2, field.Precision);
                break;
            case ParquetType.Date: logical = 6; converted = 6; break;
            case >= ParquetType.TimeMillis and <= ParquetType.TimestampNanos:
                bool timestamp = field.Type >= ParquetType.TimestampMillis;
                logical = timestamp ? 8 : 7;
                int unit = 1 + field.Type - (timestamp ? ParquetType.TimestampMillis : ParquetType.TimeMillis);
                if (unit != 3 && field.Physical != 7) converted = (timestamp ? 8 : 6) + unit;
                parameters.Put(1, field.IsAdjustedToUtc).Put(2, new Compact().Put(unit, new Compact()));
                break;
            case >= ParquetType.Int8 and <= ParquetType.UInt64:
                bool signed = field.Type <= ParquetType.Int64;
                int index = field.Type - (signed ? ParquetType.Int8 : ParquetType.UInt8);
                logical = 10;
                converted = (signed ? 15 : 11) + index;
                parameters.Add(1, CompactType.Byte, 8L << index).Put(2, signed);
                break;
            case ParquetType.Uuid: logical = 14; break;
        }
        if (converted >= 0) item.Put(6, converted);
        if (logical != 0) item.Put(10, new Compact().Put(logical, parameters));
        yield return item;
        foreach (var child in field.Children)
            foreach (var nested in Encode(child)) yield return nested;
    }
}

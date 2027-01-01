using System.ComponentModel;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.Serialization;
#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
#endif

namespace OfficeIMO.Data;

internal sealed partial class AutomaticRowMappingPlan<
    [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicConstructors)] T> {
    internal const int MaximumCachedHeaderCount = 256;
    internal const int MaximumCachedHeaderCharacters = 16 * 1024;

    private readonly MappingBinding[] _bindings;
    private readonly MappingBinding[] _assignmentBindings;
    private readonly ConstructorBinding? _constructor;
    private readonly Func<DbDataReader, T>? _fastReaderMap;
    // Per-row qualification reads these flat arrays instead of each binding's property metadata.
    private readonly int[] _qualificationOrdinals;
    private readonly Type[] _qualificationTypes;
    private static CacheEntry? _cachedPlan;

    private AutomaticRowMappingPlan(
        MappingBinding[] bindings,
        ConstructorBinding? constructor,
        Func<DbDataReader, T>? fastReaderMap) {
        _bindings = bindings;
        _constructor = constructor;
        _assignmentBindings = constructor is null ? bindings
            : bindings.Where(binding => !constructor.Contains(binding.Property)).ToArray();
        _fastReaderMap = fastReaderMap;
        _qualificationOrdinals = new int[bindings.Length];
        _qualificationTypes = new Type[bindings.Length];
        for (int index = 0; index < bindings.Length; index++) {
            _qualificationOrdinals[index] = bindings[index].ColumnIndex;
            _qualificationTypes[index] = bindings[index].Property.ValueType;
        }
    }

    internal bool HasMappedValue(DbDataReader reader) {
        var filter = reader as IDataReaderMappedRowFilter;
        foreach (int ordinal in _qualificationOrdinals) {
            if (filter?.HasMappedCellValue(ordinal) ?? !reader.IsDBNull(ordinal)) return true;
        }
        return false;
    }

    internal static AutomaticRowMappingPlan<T> Create(
        IReadOnlyList<string> headers,
        bool requireAllColumnsMapped = false) {
        CacheEntry? cached = System.Threading.Volatile.Read(ref _cachedPlan);
        if (cached is not null && cached.Matches(headers, requireAllColumnsMapped)) {
            return cached.Plan;
        }

        AutomaticPropertySetter?[] mapped = new AutomaticPropertySetter?[headers.Count];
        var assigned = new HashSet<AutomaticPropertySetter>();
        MapPass(headers, mapped, assigned, AutomaticMappingCache.Exact, static value => value, "with that exact name");
        MapPass(headers, mapped, assigned, AutomaticMappingCache.Insensitive, static value => value, "when casing is ignored");
        MapPass(headers, mapped, assigned, AutomaticMappingCache.Aliases, static value => value, "through a declared alias");
        MapPass(headers, mapped, assigned, AutomaticMappingCache.Canonical, Canonicalize, "when punctuation is ignored");
        MapPass(headers, mapped, assigned, AutomaticMappingCache.CanonicalAliases, Canonicalize, "through a normalized alias");

        if (requireAllColumnsMapped) {
            string[] unmappedHeaders = headers
                .Where((header, index) => mapped[index] is null && !string.IsNullOrWhiteSpace(header))
                .ToArray();
            if (unmappedHeaders.Length > 0) {
                throw new DataMappingException(
                    $"Typed mapping for '{typeof(T).Name}' is strict and could not resolve columns: {string.Join(", ", unmappedHeaders.Select(static header => $"'{header}'"))}.");
            }
        }

        MappingBinding[] bindings = mapped
            .Select((property, index) => property is null
                ? default(MappingBinding?)
                : new MappingBinding(index, property))
            .Where(static binding => binding.HasValue)
            .Select(static binding => binding!.Value)
            .ToArray();

        if (bindings.Length == 0) {
            throw new DataMappingException($"No columns match assignable properties or constructor parameters on {typeof(T).Name}.");
        }
        ConstructorBinding? constructor = CreateConstructorBinding(bindings);
        if (bindings.Any(binding => !binding.Property.CanAssign
                && (constructor is null || !constructor.Contains(binding.Property)))) {
            throw new DataMappingException($"A read-only mapped property on {typeof(T).Name} has no constructor parameter.");
        }
        var plan = new AutomaticRowMappingPlan<T>(bindings, constructor, CreateFastReaderMap(bindings, constructor));
        if (IsHeaderShapeCacheable(headers)) {
            System.Threading.Volatile.Write(
                ref _cachedPlan,
                new CacheEntry(headers.ToArray(), requireAllColumnsMapped, plan));
        }
        return plan;
    }

    internal static bool IsHeaderShapeCacheable(IReadOnlyList<string> headers) {
        if (headers.Count > MaximumCachedHeaderCount) return false;

        int remainingCharacters = MaximumCachedHeaderCharacters;
        for (int index = 0; index < headers.Count; index++) {
            string header = headers[index];
            if (header.Length > remainingCharacters) return false;
            remainingCharacters -= header.Length;
        }
        return true;
    }

    internal T MapRow(
        Func<int, object?> getValue,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include) {
        T instance = _constructor is null ? Activator.CreateInstance<T>()
            : _constructor.Create(binding => getValue(binding.ColumnIndex),
                culture, dateTimeFormats, typeConverter, errorValuePolicy);
        foreach (MappingBinding binding in _assignmentBindings) {
            instance = binding.Apply(instance, getValue(binding.ColumnIndex), culture, dateTimeFormats, typeConverter, errorValuePolicy);
        }
        return instance;
    }

    internal T MapValues(
        object?[] values,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include) {
        T instance = _constructor is null ? Activator.CreateInstance<T>()
            : _constructor.Create(binding => values[binding.ColumnIndex],
                culture, dateTimeFormats, typeConverter, errorValuePolicy);
        foreach (MappingBinding binding in _assignmentBindings) {
            instance = binding.Apply(
                instance,
                values[binding.ColumnIndex],
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy);
        }
        return instance;
    }

    internal void CaptureReaderValues(DbDataReader reader, object?[] values) => CaptureReaderValues(reader, values, preserveConverterInput: false);

    internal void CaptureReaderValues(DbDataReader reader, object?[] values, bool preserveConverterInput) {
        DbDataReader fastReader = preserveConverterInput
            ? reader
            : (reader as IDataReaderMappingRowSource)?.CurrentRowReader ?? reader;
        foreach (MappingBinding binding in _bindings) {
            values[binding.ColumnIndex] = preserveConverterInput
                ? DataReaderMappingValue.Read(reader, binding.ColumnIndex, binding.Property.ValueType)
                : binding.Property.ReadReaderValue(reader, fastReader, binding.ColumnIndex);
        }
    }

    private bool HasIncompatibleReaderValue(in RowReaderQualification qualification) {
        if (qualification.RowQualification is not null) {
            return !qualification.RowQualification.CanUseNonNullTypedGetters(qualification.RowQualificationState!);
        }
        return HasIncompatibleReaderValue(qualification.Reader, qualification.Compatibility);
    }

    private bool HasIncompatibleReaderValue(DbDataReader reader, IDataReaderTypedMappingCompatibility? compatibility) {
        // MapReaderRow already requires the fast-value contract. Native readers can
        // prove conversion and presence together without a second virtual null probe.
        int[] ordinals = _qualificationOrdinals;
        if (compatibility is not null) {
            Type[] types = _qualificationTypes;
            for (int index = 0; index < ordinals.Length; index++) {
                if (!compatibility.CanUseNonNullTypedGetter(ordinals[index], types[index])) return true;
            }
        } else {
            for (int index = 0; index < ordinals.Length; index++) {
                if (reader.IsDBNull(ordinals[index])) return true;
            }
        }
        return false;
    }

    internal T MapReaderRow(
        DbDataReader reader,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include,
        DbDataReader? rowReader = null) =>
        MapReaderRow(reader, Qualify(rowReader ?? reader, typeConverter),
            culture, dateTimeFormats, typeConverter, errorValuePolicy);

    /// <summary>
    /// Resolves once what a row reader supports for typed mapping. The result depends only on the
    /// reader's type and the converter, so enumeration reuses it until the row reader changes.
    /// </summary>
    internal RowReaderQualification Qualify(
        DbDataReader rowReader,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter) {
        bool usesFastMap = typeConverter is null && _fastReaderMap is not null && rowReader is IDataReaderFastMappingValues;
        var compatibility = rowReader as IDataReaderTypedMappingCompatibility;
        if (usesFastMap && compatibility is IDataReaderTypedRowQualification rowQualification) {
            object? state = rowQualification.PrepareNonNullTypedRowQualification(_qualificationOrdinals, _qualificationTypes);
            if (state is not null) return new(rowReader, usesFastMap, compatibility, rowQualification, state);
        }
        return new(rowReader, usesFastMap, compatibility, null, null);
    }

    /// <summary>
    /// Maps the current row. Qualification and typed getters run on the row reader that owns the
    /// current row, while the conversion fallback keeps the outer reader.
    /// </summary>
    internal T MapReaderRow(
        DbDataReader reader,
        in RowReaderQualification qualification,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy) {
        if (qualification.UsesFastMap && !HasIncompatibleReaderValue(qualification)) {
            try {
                return _fastReaderMap!(qualification.Reader);
            } catch (TypedReaderValueException) {
            }
        }

        return MapReaderRowSlow(reader, culture, dateTimeFormats, typeConverter, errorValuePolicy);
    }

    /// <summary>Maps the current row. With a collector, a row with a bad cell adds its bad cells and returns false.</summary>
    internal bool TryMapReaderRow(
        DbDataReader reader,
        in RowReaderQualification qualification,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        RowMappingErrorCollector? errors,
        out T row) {
        if (errors is null) {
            row = MapReaderRow(reader, qualification, culture, dateTimeFormats, typeConverter, errorValuePolicy);
            return true;
        }
        try {
            row = MapReaderRow(reader, qualification, culture, dateTimeFormats, typeConverter, errorValuePolicy);
            return true;
        } catch (Exception exception) when (RowMappingErrorCollector.IsCellFailure(exception)) {
            if (!AddBadCells(culture, dateTimeFormats, typeConverter, errorValuePolicy, errors)
                && (_constructor is null || !errors.AddRejectedRow(exception))) throw;
            row = default!;
            return false;
        }
    }

    private bool AddBadCells(
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        RowMappingErrorCollector errors) {
        bool found = false;
        foreach (MappingBinding binding in _bindings) {
            Type target = _constructor?.GetParameterType(binding.Property) ?? binding.Property.ValueType;
            found |= errors.AddIfBad(binding.ColumnIndex, target, (object? value, out string? error) =>
                DataValueConverter.TryConvert(value, target, culture, dateTimeFormats, typeConverter, errorValuePolicy, out _, out error));
        }
        return found;
    }

    internal readonly struct RowReaderQualification {
        internal RowReaderQualification(DbDataReader reader, bool usesFastMap,
            IDataReaderTypedMappingCompatibility? compatibility,
            IDataReaderTypedRowQualification? rowQualification, object? rowQualificationState) {
            Reader = reader;
            UsesFastMap = usesFastMap;
            Compatibility = compatibility;
            RowQualification = rowQualification;
            RowQualificationState = rowQualificationState;
        }

        internal DbDataReader Reader { get; }
        internal bool UsesFastMap { get; }
        internal IDataReaderTypedMappingCompatibility? Compatibility { get; }
        internal IDataReaderTypedRowQualification? RowQualification { get; }
        internal object? RowQualificationState { get; }
    }

    internal Func<DbDataReader, T>? GetFastReaderMap(
        DbDataReader reader,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter) =>
        typeConverter is null &&
        _fastReaderMap is not null &&
        reader is not IDataReaderTypedMappingCompatibility &&
        reader is IDataReaderFastMappingValues { HasOnlyNonNullFastValues: true }
            ? _fastReaderMap
            : null;

    internal T MapReaderRowSlow(
        DbDataReader reader,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy) {
        T instance = _constructor is null ? Activator.CreateInstance<T>()
            : _constructor.Create(binding => DataReaderMappingValue.Read(reader, binding.ColumnIndex, binding.Property.ValueType),
                culture, dateTimeFormats, typeConverter, errorValuePolicy);
        foreach (MappingBinding binding in _assignmentBindings) {
            instance = binding.ApplyReader(
                instance,
                reader,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy);
        }
        return instance;
    }

    private static void MapPass(
        IReadOnlyList<string> headers,
        AutomaticPropertySetter?[] mapped,
        HashSet<AutomaticPropertySetter> assigned,
        IReadOnlyDictionary<string, AutomaticPropertySetter[]> lookup,
        Func<string, string> keySelector,
        string ambiguityDescription) {
        for (int columnIndex = 0; columnIndex < headers.Count; columnIndex++) {
            if (mapped[columnIndex] is not null) continue;
            string key = keySelector(headers[columnIndex]);
            if (key.Length == 0 || !lookup.TryGetValue(key, out AutomaticPropertySetter[]? candidates)) continue;

            AutomaticPropertySetter? match = null;
            foreach (AutomaticPropertySetter candidate in candidates) {
                if (assigned.Contains(candidate)) continue;
                if (match is not null) {
                    throw new DataMappingException(
                        $"Column '{headers[columnIndex]}' matches multiple writable properties on {typeof(T).Name} {ambiguityDescription}.");
                }
                match = candidate;
            }
            if (match is null) continue;
            mapped[columnIndex] = match;
            assigned.Add(match);
        }
    }

    private static string Canonicalize(string value) {
        var builder = new System.Text.StringBuilder(value.Length);
        foreach (char character in value) {
            if (char.IsLetterOrDigit(character)) builder.Append(char.ToUpperInvariant(character));
        }
        return builder.ToString();
    }

    private readonly struct MappingBinding {
        private readonly AutomaticPropertySetter _property;

        internal MappingBinding(int columnIndex, AutomaticPropertySetter property) {
            ColumnIndex = columnIndex;
            _property = property;
        }

        internal int ColumnIndex { get; }

        internal AutomaticPropertySetter Property => _property;

        internal T Apply(
            T instance,
            object? rawValue,
            CultureInfo culture,
            IReadOnlyList<string>? dateTimeFormats,
            Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            DataMappingErrorValuePolicy errorValuePolicy) {
            if (!DataValueConverter.TryConvert(rawValue, _property.ValueType, culture, dateTimeFormats, typeConverter, errorValuePolicy, out object? converted, out string? error)) {
                throw new DataMappingException(
                    $"Column value cannot be assigned to {typeof(T).Name}.{_property.Name}: {error}");
            }
            return _property.Assign(instance, converted);
        }

        internal T ApplyReader(
            T instance,
            DbDataReader reader,
            CultureInfo culture,
            IReadOnlyList<string>? dateTimeFormats,
            Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            DataMappingErrorValuePolicy errorValuePolicy) {
            return _property.ApplyReader(
                instance,
                reader,
                ColumnIndex,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy);
        }
    }

    private sealed class AutomaticPropertySetter {
        private readonly Func<T, object?, T> _assign;
        private readonly Func<T, DbDataReader, int, T>? _assignReader;
        private readonly Func<DbDataReader, int, object?>? _readReaderValue;

        internal AutomaticPropertySetter(
            PropertyInfo property,
            Func<T, object?, T> assign,
            Func<T, DbDataReader, int, T>? assignReader,
            Func<DbDataReader, int, object?>? readReaderValue) {
            Property = property;
            Name = property.Name;
            ValueType = property.PropertyType;
            _assign = assign;
            _assignReader = assignReader;
            _readReaderValue = readReaderValue;
        }

        internal PropertyInfo Property { get; }
        internal string Name { get; }
        internal Type ValueType { get; }
        internal bool CanAssign => Property.SetMethod?.IsPublic == true;
        internal bool SupportsTypedSnapshot => _assignReader is not null && CanAssign;

        internal T Assign(T instance, object? value) => _assign(instance, value);

        internal object? ReadReaderValue(DbDataReader reader, DbDataReader fastReader, int ordinal) {
            bool nonNullTypedValue = _readReaderValue is not null &&
                DataReaderTypedMappingCompatibility.CanUseNonNullTypedGetter(fastReader, ordinal, ValueType);
            if (!nonNullTypedValue && reader.IsDBNull(ordinal)) return null;
            if (_readReaderValue is not null &&
                (nonNullTypedValue || DataReaderTypedMappingCompatibility.CanUseTypedGetter(fastReader, ordinal, ValueType))) {
                try {
                    return _readReaderValue(fastReader, ordinal);
                } catch (InvalidCastException) {
                } catch (FormatException) {
                } catch (OverflowException) {
                } catch (NotSupportedException) {
                } catch (NotImplementedException) {
                }
            }
            object? value = DataReaderMappingValue.Read(reader, ordinal, ValueType);
            return ReferenceEquals(value, DBNull.Value) ? null : value;
        }

        internal T ApplyReader(
            T instance,
            DbDataReader reader,
            int ordinal,
            CultureInfo culture,
            IReadOnlyList<string>? dateTimeFormats,
            Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            DataMappingErrorValuePolicy errorValuePolicy) {
            if (_assignReader is not null &&
                typeConverter is null &&
                DataReaderTypedMappingCompatibility.CanUseTypedGetter(reader, ordinal, ValueType) &&
                !reader.IsDBNull(ordinal)) {
                try {
                    return _assignReader(instance, reader, ordinal);
                } catch (TypedReaderValueException) {
                }
            }

            object? rawValue = DataReaderMappingValue.Read(reader, ordinal, ValueType);
            if (!DataValueConverter.TryConvert(
                ReferenceEquals(rawValue, DBNull.Value) ? null : rawValue,
                ValueType,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy,
                out object? converted,
                out string? error)) {
                throw new DataMappingException(
                    $"Column value cannot be assigned to {typeof(T).Name}.{Name}: {error}");
            }
            return _assign(instance, converted);
        }
    }

    private static class AutomaticMappingCache {
        internal static readonly Dictionary<string, AutomaticPropertySetter[]> Exact;
        internal static readonly Dictionary<string, AutomaticPropertySetter[]> Insensitive;
        internal static readonly Dictionary<string, AutomaticPropertySetter[]> Aliases;
        internal static readonly Dictionary<string, AutomaticPropertySetter[]> Canonical;
        internal static readonly Dictionary<string, AutomaticPropertySetter[]> CanonicalAliases;

        static AutomaticMappingCache() {
            AutomaticPropertySetter[] properties = PublicInstanceProperties.Get(typeof(T))
                .Where(static property => property.SetMethod?.IsPublic == true || CanBindConstructorProperty(property))
                .Select(static property => new AutomaticPropertySetter(
                    property,
                    CreateAssignment(property),
                    CreateReaderAssignment(property),
                    CreateReaderValueAccessor(property)))
                .ToArray();
            Exact = CreateLookup(properties, static property => property.Name, StringComparer.Ordinal);
            Insensitive = CreateLookup(properties, static property => property.Name, StringComparer.OrdinalIgnoreCase);
            Aliases = CreateAliasLookup(properties, canonical: false);
            Canonical = CreateLookup(properties, static property => Canonicalize(property.Name), StringComparer.Ordinal);
            CanonicalAliases = CreateAliasLookup(properties, canonical: true);
        }
    }

    private static Dictionary<string, AutomaticPropertySetter[]> CreateAliasLookup(
        IEnumerable<AutomaticPropertySetter> properties,
        bool canonical) {
        IEqualityComparer<string> comparer = canonical ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase;
        return properties
            .SelectMany(property => GetAliases(property.Property)
                .Select(alias => new { Key = canonical ? Canonicalize(alias) : alias, Property = property }))
            .Where(static item => item.Key.Length > 0)
            .GroupBy(static item => item.Key, comparer)
            .ToDictionary(
                static group => group.Key,
                static group => group.Select(static item => item.Property).Distinct().ToArray(),
                comparer);
    }

    private static IEnumerable<string> GetAliases(PropertyInfo property) {
        var aliases = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        object[] attributes = Attribute.GetCustomAttributes(property, inherit: true);
        if (attributes.OfType<DisplayNameAttribute>().FirstOrDefault()?.DisplayName is { } displayName &&
            !string.IsNullOrWhiteSpace(displayName)) {
            aliases.Add(displayName);
        }
        if (attributes.OfType<DataMemberAttribute>().FirstOrDefault()?.Name is { } dataMemberName &&
            !string.IsNullOrWhiteSpace(dataMemberName)) {
            aliases.Add(dataMemberName);
        }
        foreach (IDataColumnAliasProvider provider in attributes.OfType<IDataColumnAliasProvider>()) {
            foreach (string alias in provider.ColumnAliases) {
                if (!string.IsNullOrWhiteSpace(alias)) aliases.Add(alias);
            }
        }
        return aliases;
    }

    private static Dictionary<string, AutomaticPropertySetter[]> CreateLookup(
        IEnumerable<AutomaticPropertySetter> properties,
        Func<AutomaticPropertySetter, string> getKey,
        IEqualityComparer<string> comparer) {
        return properties
            .Select(property => new { Key = getKey(property), Property = property })
            .Where(static item => item.Key.Length > 0)
            .GroupBy(static item => item.Key, comparer)
            .ToDictionary(
                static group => group.Key,
                static group => group.Select(static item => item.Property).ToArray(),
                comparer);
    }

    private static Func<T, object?, T> CreateAssignment(PropertyInfo property) {
#if NET8_0_OR_GREATER
        if (!RuntimeFeature.IsDynamicCodeSupported) return CreateReflectionAssignment(property);
#endif
        try {
            ParameterExpression target = Expression.Parameter(typeof(T), "target");
            ParameterExpression value = Expression.Parameter(typeof(object), "value");
            BinaryExpression assignment = Expression.Assign(
                Expression.Property(target, property),
                Expression.Convert(value, property.PropertyType));
            BlockExpression body = Expression.Block(assignment, target);
            return Expression.Lambda<Func<T, object?, T>>(body, target, value).Compile();
        } catch {
            return CreateReflectionAssignment(property);
        }
    }

    private static Func<T, object?, T> CreateReflectionAssignment(PropertyInfo property) =>
        (target, value) => {
            object boxed = target!;
            property.SetValue(boxed, value, index: null);
            return (T)boxed;
        };

    private static Func<T, DbDataReader, int, T>? CreateReaderAssignment(PropertyInfo property) {
#if NET8_0_OR_GREATER
        if (!RuntimeFeature.IsDynamicCodeSupported) return null;
#endif
        MethodInfo? getter = GetTypedGetter(property.PropertyType);
        if (getter is null) return null;

        try {
            ParameterExpression target = Expression.Parameter(typeof(T), "target");
            ParameterExpression reader = Expression.Parameter(typeof(DbDataReader), "reader");
            ParameterExpression ordinal = Expression.Parameter(typeof(int), "ordinal");
            ParameterExpression value = Expression.Variable(property.PropertyType, "value");
            NewExpression fallbackException = Expression.New(typeof(TypedReaderValueException));
            BinaryExpression readValue = Expression.Assign(
                value,
                Expression.Call(reader, getter, ordinal));
            TryExpression guardedRead = Expression.TryCatch(
                readValue,
                Expression.Catch(
                    typeof(InvalidCastException),
                    Expression.Throw(fallbackException, property.PropertyType)),
                Expression.Catch(
                    typeof(FormatException),
                    Expression.Throw(fallbackException, property.PropertyType)),
                Expression.Catch(
                    typeof(OverflowException),
                    Expression.Throw(fallbackException, property.PropertyType)));
            BinaryExpression assignment = Expression.Assign(
                Expression.Property(target, property),
                value);
            BlockExpression body = Expression.Block(
                new[] { value },
                guardedRead,
                assignment,
                target);
            return Expression.Lambda<Func<T, DbDataReader, int, T>>(body, target, reader, ordinal).Compile();
        } catch {
            return null;
        }
    }

    private static Func<DbDataReader, int, object?>? CreateReaderValueAccessor(PropertyInfo property) {
#if NET8_0_OR_GREATER
        if (!RuntimeFeature.IsDynamicCodeSupported) return null;
#endif
        MethodInfo? getter = GetTypedGetter(property.PropertyType);
        if (getter is null) return null;
        try {
            ParameterExpression reader = Expression.Parameter(typeof(DbDataReader), "reader");
            ParameterExpression ordinal = Expression.Parameter(typeof(int), "ordinal");
            UnaryExpression value = Expression.Convert(
                Expression.Call(reader, getter, ordinal),
                typeof(object));
            return Expression.Lambda<Func<DbDataReader, int, object?>>(value, reader, ordinal).Compile();
        } catch {
            return null;
        }
    }

    private static Func<DbDataReader, T>? CreateFastReaderMap(MappingBinding[] bindings, ConstructorBinding? constructor) {
#if NET8_0_OR_GREATER
        if (!RuntimeFeature.IsDynamicCodeSupported) return null;
#endif
        var getters = new MethodInfo[bindings.Length];
        for (int index = 0; index < bindings.Length; index++) {
            MethodInfo? getter = GetTypedGetter(bindings[index].Property.ValueType);
            if (getter is null) return null;
            getters[index] = getter;
        }

        try {
            ParameterExpression reader = Expression.Parameter(typeof(DbDataReader), "reader");
            ParameterExpression instance = Expression.Variable(typeof(T), "instance");
            var values = new ParameterExpression[bindings.Length];
            var body = new List<Expression>(bindings.Length + 3);
            var reads = new Expression[bindings.Length + 1];

            for (int index = 0; index < bindings.Length; index++) {
                MappingBinding binding = bindings[index];
                ParameterExpression value = Expression.Variable(binding.Property.ValueType, $"value{index}");
                values[index] = value;
                reads[index] = Expression.Assign(
                    value,
                    Expression.Call(reader, getters[index], Expression.Constant(binding.ColumnIndex)));
            }
            // One protected region reads every column; any conversion failure takes the reflection path.
            reads[bindings.Length] = Expression.Empty();
            NewExpression fallbackException = Expression.New(typeof(TypedReaderValueException));
            body.Add(Expression.TryCatch(
                Expression.Block(reads),
                Expression.Catch(typeof(InvalidCastException), Expression.Throw(fallbackException)),
                Expression.Catch(typeof(FormatException), Expression.Throw(fallbackException)),
                Expression.Catch(typeof(OverflowException), Expression.Throw(fallbackException))));

            if (constructor is null) {
                body.Add(Expression.Assign(instance, Expression.New(typeof(T))));
            } else {
                Expression? construction = CreateConstructorCall(bindings, values, constructor);
                if (construction is null) return null;
                // A constructor that rejects the row takes the reflection path, which reports it.
                body.Add(Expression.TryCatch(
                    Expression.Assign(instance, construction),
                    Expression.Catch(
                        typeof(Exception),
                        Expression.Throw(Expression.New(typeof(TypedReaderValueException)), typeof(T)))));
            }

            for (int index = 0; index < bindings.Length; index++) {
                if (constructor is not null && constructor.Contains(bindings[index].Property)) continue;
                body.Add(Expression.Assign(
                    Expression.Property(instance, bindings[index].Property.Property),
                    values[index]));
            }
            body.Add(instance);

            var variables = new ParameterExpression[values.Length + 1];
            variables[0] = instance;
            Array.Copy(values, 0, variables, 1, values.Length);
            return Expression.Lambda<Func<DbDataReader, T>>(
                Expression.Block(variables, body),
                reader).Compile();
        } catch {
            return null;
        }
    }

    /// <summary>
    /// Passes the typed column values straight to the bound constructor. Returns null when a
    /// parameter needs a conversion or a default the reflection path supplies.
    /// </summary>
    private static Expression? CreateConstructorCall(
        MappingBinding[] bindings,
        ParameterExpression[] values,
        ConstructorBinding constructor) {
        ParameterInfo[] parameters = constructor.Parameters;
        var arguments = new Expression[parameters.Length];
        for (int index = 0; index < parameters.Length; index++) {
            ParameterInfo parameter = parameters[index];
            if (constructor.Arguments[index] is not MappingBinding argument) {
                if (!parameter.HasDefaultValue) return null;
                arguments[index] = parameter.DefaultValue is null
                    ? Expression.Default(parameter.ParameterType)
                    : Expression.Constant(parameter.DefaultValue, parameter.ParameterType);
                continue;
            }

            int source = Array.FindIndex(bindings, binding =>
                binding.ColumnIndex == argument.ColumnIndex && ReferenceEquals(binding.Property, argument.Property));
            if (source < 0 || values[source].Type != parameter.ParameterType) return null;
            arguments[index] = values[source];
        }

        return Expression.New(constructor.Constructor, arguments);
    }

    internal sealed class TypedReaderValueException : Exception {
    }

    private static MethodInfo? GetTypedGetter(Type type) {
        string? getterName = type == typeof(string) ? nameof(DbDataReader.GetString)
            : type == typeof(bool) ? nameof(DbDataReader.GetBoolean)
            : type == typeof(byte) ? nameof(DbDataReader.GetByte)
            : type == typeof(char) ? nameof(DbDataReader.GetChar)
            : type == typeof(DateTime) ? nameof(DbDataReader.GetDateTime)
            : type == typeof(decimal) ? nameof(DbDataReader.GetDecimal)
            : type == typeof(double) ? nameof(DbDataReader.GetDouble)
            : type == typeof(float) ? nameof(DbDataReader.GetFloat)
            : type == typeof(Guid) ? nameof(DbDataReader.GetGuid)
            : type == typeof(short) ? nameof(DbDataReader.GetInt16)
            : type == typeof(int) ? nameof(DbDataReader.GetInt32)
            : type == typeof(long) ? nameof(DbDataReader.GetInt64)
            : null;
        return getterName is null
            ? null
            : typeof(DbDataReader).GetMethod(getterName, new[] { typeof(int) });
    }

    private sealed class CacheEntry {
        internal CacheEntry(
            string[] headers,
            bool requireAllColumnsMapped,
            AutomaticRowMappingPlan<T> plan) {
            Headers = headers;
            RequireAllColumnsMapped = requireAllColumnsMapped;
            Plan = plan;
        }

        private string[] Headers { get; }
        private bool RequireAllColumnsMapped { get; }
        internal AutomaticRowMappingPlan<T> Plan { get; }

        internal bool Matches(IReadOnlyList<string> headers, bool requireAllColumnsMapped) {
            if (RequireAllColumnsMapped != requireAllColumnsMapped || Headers.Length != headers.Count) {
                return false;
            }

            for (int index = 0; index < Headers.Length; index++) {
                if (!string.Equals(Headers[index], headers[index], StringComparison.Ordinal)) return false;
            }
            return true;
        }
    }
}

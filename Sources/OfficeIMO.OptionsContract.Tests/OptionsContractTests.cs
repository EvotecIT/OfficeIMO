using System.Collections;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>
/// Checks every public export, conversion, render, save and write options type in the shipped libraries against
/// the options rules in Docs/officeimo.export-options-design.md. Types listed in PendingOptionsTypes.txt have not
/// moved to those rules yet; each family change removes its entries, and the list must be empty before 4.0 ships.
/// </summary>
public sealed class OptionsContractTests {
    private static readonly Regex ScopeName = new("(Export|Conversion|Convert|Render|Rendering|Save|Write|Writer)Options$", RegexOptions.CultureInvariant);

    // Rule 14: switch and limit prefixes that the vocabulary replaces.
    private static readonly Regex DisallowedPrefix = new("^(Is|Use|Enable|Allow|Emit|Apply|Maximum|No|Disable|Skip|Suppress)[A-Z]", RegexOptions.CultureInvariant);

    // Rule 9: the only options types meant to be derived from.
    private static readonly HashSet<string> DerivableBases = new(StringComparer.Ordinal) {
        "OfficeIMO.OfficeImageExportOptions",
        "OfficeIMO.Archives.ArchiveWriterOptions",
        // The base of CsvWriterOptions, so a streaming CSV writer starts from the same dialect settings as Save.
        "OfficeIMO.Csv.CsvSaveOptions",
        // Used on its own for HTML images, and the base of HTML to PDF, email and EPUB rendering.
        "OfficeIMO.Html.HtmlRenderOptions"
    };

    // Decision 19: settings for one rendering step inside an export, not output options of their own.
    private static readonly HashSet<string> SettingGroups = new(StringComparer.Ordinal) {
        // How any file is put on disk, for OfficeFile. The content is the caller's, so there is no loss, culture or progress.
        "OfficeIMO.OfficeFileWriteOptions",
        "OfficeIMO.OfficeChartRenderOptions",
        "OfficeIMO.Drawing.OfficeIccRasterConversionOptions",
        "OfficeIMO.Drawing.OfficeInkRenderOptions",
        "OfficeIMO.Drawing.OfficeMathRenderOptions",
        // Renders one page into an in-memory raster; encoded page images use DjVuImageExportOptions.
        "OfficeIMO.DjVu.DjVuRenderOptions",
        // Limits for projecting a document to and from the shared in-memory model; nothing is written.
        "OfficeIMO.DocBook.DocBookConversionOptions",
        "OfficeIMO.Opml.OpmlConversionOptions",
        // Route settings passed through OfficeConversionOptions.RouteOptions, which owns the output policy.
        "OfficeIMO.Workflows.OfficeReportExportOptions"
    };

    // Values whose absence means "off" rather than a settings group with defaults: encryption needs a password, so there is
    // no meaningful default instance. Null on a new options object is the documented default for these.
    private static readonly HashSet<string> OptionalValues = new(StringComparer.Ordinal) {
        "OfficeIMO.Pdf.PdfStandardEncryptionOptions",
        "OfficeIMO.OpenDocument.OdfEncryptionOptions",
        // Null verifies with a key generated for the run; a default instance would fix the digest key.
        "OfficeIMO.Email.EmailSemanticComparisonOptions",
        // Null skips validating generated ADF against a destination.
        "OfficeIMO.Adf.AdfValidationOptions",
        // Null formats rows on one thread; parallel row formatting is opt-in.
        "OfficeIMO.Csv.CsvWriteParallelOptions",
        // A ChartForgeX type without a copy method. Null uses its defaults, and an assigned instance is passed through.
        "ChartForgeX.VisualArtifacts.VisualArtifactRenderOptions"
    };

    // Types that hold one settings group per route or format. Null keeps the route's own defaults, which can differ by
    // output profile (routed conversions) or between CSV and TSV (data conversions).
    private static readonly HashSet<string> RouteSettings = new(StringComparer.Ordinal) {
        "OfficeIMO.OfficeConversionOptions",
        "OfficeIMO.Data.Conversions.DataConversionOptions"
    };

    [Fact]
    public void ShippedLibrariesAreReferenced() {
        string root = RepositoryRoot();
        string[] expected = Directory.EnumerateDirectories(Path.Combine(root, "Sources"))
            .SelectMany(directory => Directory.EnumerateFiles(directory, "*.csproj", SearchOption.TopDirectoryOnly))
            .Where(IsShippedLibrary)
            .Select(Path.GetFileNameWithoutExtension)
            .OfType<string>()
            .OrderBy(name => name, StringComparer.Ordinal)
            .ToArray();
        string[] missing = expected.Where(name => !File.Exists(Path.Combine(AppContext.BaseDirectory, name + ".dll"))).ToArray();

        Assert.True(expected.Length > 100, "The shipped library scan found too few projects to be trusted.");
        Assert.True(missing.Length == 0,
            "Add these shipped libraries to OfficeIMO.OptionsContract.Tests.csproj so their options are checked:\n" + string.Join("\n", missing));
    }

    [Fact]
    public void OptionsTypesFollowTheContract() {
        Type[] types = OptionsTypes().ToArray();
        HashSet<string> pending = PendingTypes();
        var failures = new List<string>();
        var compliantButPending = new List<string>();

        foreach (Type type in types) {
            List<string> violations = Violations(type);
            string name = type.FullName!;
            if (pending.Contains(name)) {
                if (violations.Count == 0) compliantButPending.Add(name);
            } else {
                failures.AddRange(violations.Select(violation => name + ": " + violation));
            }
        }

        string[] unknownPending = pending.Except(types.Select(type => type.FullName!), StringComparer.Ordinal).ToArray();

        Assert.True(types.Length > 100, "The options scan found too few types to be trusted.");
        Assert.True(failures.Count == 0, "Options types break the contract:\n" + string.Join("\n", failures));
        Assert.True(compliantButPending.Count == 0,
            "These types now follow the contract; remove them from PendingOptionsTypes.txt:\n" + string.Join("\n", compliantButPending));
        Assert.True(unknownPending.Length == 0,
            "PendingOptionsTypes.txt names types that no longer exist; remove them:\n" + string.Join("\n", unknownPending));
    }

    [Fact]
    public void ReportsAreDeliveredThroughOptionsNotOutParameters() {
        string[] offenders = PublicMethods()
            .Where(method => method.Name != "Deconstruct" && method.GetParameters().Any(parameter =>
                parameter.IsOut && typeof(OfficeConversionReport).IsAssignableFrom(parameter.ParameterType.GetElementType())))
            .Select(Describe).ToArray();

        Assert.True(offenders.Length == 0,
            "Return the value and deliver the report through OnReport on the options:\n" + string.Join("\n", offenders));
    }

    [Fact]
    public void CancellationIsAParameterNeverASetting() {
        // Covers every options and settings type, not only the output options checked above, plus any type that lets the caller
        // assign a token. An immutable request or context handed to a provider for one call may carry that call's token read-only.
        string[] offenders = ShippedTypes()
            .SelectMany(type => type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)
                .Where(property => (Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType) == typeof(CancellationToken))
                .Where(property => property.SetMethod?.IsPublic == true || SettingsName.IsMatch(type.Name))
                .Select(property => type.FullName + "." + property.Name))
            .ToArray();

        Assert.True(offenders.Length == 0,
            "Take the CancellationToken as the last method parameter instead of a property:\n" + string.Join("\n", offenders));
    }

    private static readonly Regex SettingsName = new("(Options|Settings)$", RegexOptions.CultureInvariant);

    [Fact]
    public void LoadHasOneOverloadPerSource() {
        string[] offenders = PublicMethods()
            .Where(method => method.IsStatic && method.Name is ("Load" or "LoadAsync") && method.GetParameters().Length > 0)
            .GroupBy(method => (method.DeclaringType, method.Name, Source: method.GetParameters()[0].ParameterType))
            .Where(group => group.Count() > 1)
            .SelectMany(group => group.Select(Describe)).ToArray();

        Assert.True(offenders.Length == 0,
            "Take options and the cancellation token as optional parameters of one Load per source:\n" + string.Join("\n", offenders));
    }

    [Fact]
    public void ConversionsTakeOutputOptions() {
        string[] offenders = PublicMethods()
            .Where(method => method.IsStatic && method.IsDefined(typeof(ExtensionAttribute), false)
                && (method.Name.StartsWith("SaveAs", StringComparison.Ordinal)
                    || Regex.IsMatch(method.Name, "^To(Word|Excel|PowerPoint|Pdf|VisualPdf|Markdown|Html|Rtf|Images?|OpenDocument|Epub)(Async)?$")))
            .SelectMany(method => method.GetParameters().Select(parameter => parameter.ParameterType)
                .Where(type => type.Name.EndsWith("Options", StringComparison.Ordinal) && !type.Name.EndsWith("LoadOptions", StringComparison.Ordinal)
                    && type.Namespace?.StartsWith("OfficeIMO", StringComparison.Ordinal) == true
                    && !typeof(OfficeOutputOptions).IsAssignableFrom(type))
                .Select(type => Describe(method) + " takes " + type.Name))
            .ToArray();

        Assert.True(offenders.Length == 0, "Conversion options must derive from OfficeOutputOptions:\n" + string.Join("\n", offenders));
    }

    internal static IEnumerable<MethodInfo> PublicMethods() => ShippedTypes()
        .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly));

    internal static string Describe(MethodInfo method) => method.DeclaringType!.FullName + "." + method.Name + "("
        + string.Join(", ", method.GetParameters().Select(parameter => (parameter.IsOut ? "out " : "") + parameter.ParameterType.Name)) + ")";

    internal static List<string> Violations(Type type) {
        var violations = new List<string>();
        bool derivable = DerivableBases.Contains(type.FullName!);

        if (!type.IsSealed && !derivable) violations.Add("must be sealed");
        // Rule 13: every output options type shares the base, except the setting groups.
        if (!SettingGroups.Contains(type.FullName!) && !typeof(OfficeOutputOptions).IsAssignableFrom(type)) {
            violations.Add("must derive from OfficeOutputOptions");
        }
        ConstructorInfo? constructor = type.IsAbstract ? null : type.GetConstructor(Type.EmptyTypes);
        if (!type.IsAbstract && constructor == null) violations.Add("needs a public parameterless constructor");
        foreach (FieldInfo field in type.GetFields(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)) {
            if (!field.IsLiteral) violations.Add("public field " + field.Name);
        }

        foreach (MethodInfo method in type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)) {
            if (!type.IsSealed && method.IsVirtual && !method.IsFinal && method.DeclaringType == type && !IsObjectOverride(method)) {
                violations.Add("public virtual member " + method.Name);
            }
        }

        foreach (PropertyInfo property in PublicProperties(type)) {
            if (IsInitOnly(property)) violations.Add(property.Name + " is init-only");
            Type propertyType = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType;
            if (propertyType == typeof(CancellationToken)) violations.Add(property.Name + " carries a CancellationToken; take it as a method parameter");
            if (propertyType.IsArray) violations.Add(property.Name + " is an array; expose IList<T> or an OfficeIMO collection");
            if (propertyType.IsGenericType && propertyType.GetGenericTypeDefinition() == typeof(List<>)) {
                violations.Add(property.Name + " is List<T>; expose IList<T> or an OfficeIMO collection");
            }
            if (DisallowedPrefix.IsMatch(property.Name)) violations.Add(property.Name + " uses a prefix the vocabulary replaces");
            if (property.Name.StartsWith("Render", StringComparison.Ordinal) && propertyType == typeof(bool)) {
                violations.Add(property.Name + " is a Render… switch; name the feature instead");
            }
        }

        if (constructor != null) {
            object? instance;
            try {
                instance = constructor.Invoke(null);
            } catch (TargetInvocationException exception) {
                violations.Add("the parameterless constructor throws " + exception.InnerException?.GetType().Name);
                return violations;
            }
            foreach (PropertyInfo property in PublicProperties(type)) {
                if (!RouteSettings.Contains(type.FullName!) && IsReadable(property) && IsNestedOptions(property.PropertyType) && !OptionalValues.Contains(property.PropertyType.FullName!)
                    && property.GetValue(instance) == null) {
                    violations.Add(property.Name + " is null on a new instance");
                }
            }
            violations.AddRange(CloneViolations(type, instance));
        }

        return violations;
    }

    private static IEnumerable<string> CloneViolations(Type type, object instance) {
        MethodInfo? clone = type.GetMethod("Clone", BindingFlags.Public | BindingFlags.Instance, Type.EmptyTypes);
        if (clone == null) {
            yield return "has no public Clone()";
            yield break;
        }

        var unset = new List<string>();
        Populate(instance, prefix: string.Empty, depth: 0, unset);
        foreach (string name in unset) yield return "the contract test has no sample value for " + name + "; add one to Candidates";

        // The baseline is taken before Clone() runs, so a Clone() that resets or changes the source is caught too.
        Dictionary<string, Entry> expected = Capture(instance);
        object? copy;
        string? failure = null;
        try {
            copy = clone.Invoke(instance, null);
        } catch (TargetInvocationException exception) {
            copy = null;
            failure = "Clone() throws " + exception.InnerException?.GetType().Name + "; it must copy without validating";
        }
        if (failure != null) {
            yield return failure;
            yield break;
        }
        if (copy == null) {
            yield return "Clone() returned null";
            yield break;
        }
        if (copy.GetType() != type) {
            yield return "Clone() returns " + copy.GetType().Name + " instead of " + type.Name;
            yield break;
        }
        foreach (string difference in Differences(expected, Capture(instance), Capture(copy))) yield return difference;
    }

    // Gives every settable property a non-default value and every get-only collection an item, including inside nested options.
    private static void Populate(object instance, string prefix, int depth, List<string> unset) {
        foreach (PropertyInfo property in PublicProperties(instance.GetType())) {
            if (!IsReadable(property)) continue;
            if (property.SetMethod is { IsPublic: true } && !IsNestedOptions(property.PropertyType)) {
                object? current = Read(() => property.GetValue(instance));
                bool set = false;
                foreach (object candidate in Candidates(property.PropertyType, current)) {
                    if (TrySet(property, instance, candidate)) {
                        set = true;
                        break;
                    }
                }
                if (!set && !SingleValueEnum(property.PropertyType)) unset.Add(prefix + property.Name + " (" + property.PropertyType.Name + ")");
            } else if (property.SetMethod is not { IsPublic: true } && Read(() => property.GetValue(instance)) is { } collection && IsCollection(collection)) {
                TryAddItem(collection);
            }
            // Assign each route's settings, so Clone() is checked for every one of them.
            if (RouteSettings.Contains(instance.GetType().FullName!) && IsNestedOptions(property.PropertyType) && property.GetValue(instance) == null)
                property.SetValue(instance, Activator.CreateInstance(property.PropertyType));
            if (depth < 3 && IsNestedOptions(property.PropertyType) && Read(() => property.GetValue(instance)) is { } nested) {
                Populate(nested, prefix + property.Name + ".", depth + 1, unset);
            }
        }
    }

    // One captured property: a nested options object, a collection's items, or a plain value.
    private sealed record Entry(object? Value, object?[]? Items, bool Nested, bool Settable = false);

    private static Dictionary<string, Entry> Capture(object instance) {
        var entries = new Dictionary<string, Entry>(StringComparer.Ordinal);
        Capture(instance, string.Empty, 0, entries);
        return entries;
    }

    private static void Capture(object instance, string prefix, int depth, Dictionary<string, Entry> entries) {
        foreach (PropertyInfo property in PublicProperties(instance.GetType())) {
            if (!IsReadable(property)) continue;
            string name = prefix + property.Name;
            object? value = property.GetValue(instance);
            if (IsNestedOptions(property.PropertyType)) {
                entries[name] = new Entry(value, null, Nested: true);
                if (value != null && depth < 3) Capture(value, name + ".", depth + 1, entries);
            } else if (value is IEnumerable items and not string && (property.SetMethod is { IsPublic: true } || IsCollection(value))) {
                entries[name] = new Entry(value, items.Cast<object?>().ToArray(), Nested: false, Settable: property.SetMethod is { IsPublic: true });
            } else if (property.SetMethod is { IsPublic: true }) {
                entries[name] = new Entry(value, null, Nested: false);
            }
        }
    }

    // Compares the source and the copy with the values captured before Clone() ran.
    private static IEnumerable<string> Differences(Dictionary<string, Entry> expected, Dictionary<string, Entry> source, Dictionary<string, Entry> copy) {
        var dropped = new List<string>();
        foreach (KeyValuePair<string, Entry> pair in expected) {
            string name = pair.Key;
            Entry wanted = pair.Value;
            if (dropped.Any(parent => name.StartsWith(parent, StringComparison.Ordinal))) continue;
            if (!source.TryGetValue(name, out Entry? before) || !Same(wanted, before)) yield return "Clone() changes the source's " + name;
            copy.TryGetValue(name, out Entry? copied);
            if (wanted.Nested) {
                if (wanted.Value == null) continue;
                if (copied?.Value == null) {
                    dropped.Add(name + ".");
                    yield return "Clone() drops the nested " + name;
                } else if (ReferenceEquals(wanted.Value, copied.Value)) {
                    yield return "Clone() shares the nested " + name;
                }
            } else if (wanted.Items != null) {
                if (copied?.Items == null || !SameItems(wanted, copied)) yield return "Clone() drops the items of " + name;
                else if (!wanted.Settable && IsCollection(wanted.Value!) && ReferenceEquals(wanted.Value, copied.Value)) yield return "Clone() shares the " + name + " collection";
            } else if (copied == null || !ValueEquals(wanted.Value, copied.Value, 0)) {
                yield return "Clone() drops " + name;
            }
        }
    }

    private static bool Same(Entry expected, Entry actual) =>
        expected.Nested ? ReferenceEquals(expected.Value, actual.Value)
        : expected.Items != null ? actual.Items != null && SameItems(expected, actual)
        : ValueEquals(expected.Value, actual.Value, 0);

    private static bool SameItems(Entry source, Entry copied) {
        object?[] left = source.Items!;
        object?[] right = copied.Items!;
        if (left.Length != right.Length) return false;
        if (source.Value is IList) return left.Zip(right, (x, y) => ValueEquals(x, y, 0)).All(same => same);
        var remaining = right.ToList();
        foreach (object? item in left) {
            int index = remaining.FindIndex(candidate => ValueEquals(candidate, item, 0));
            if (index < 0) return false;
            remaining.RemoveAt(index);
        }
        return true;
    }

    private static IEnumerable<object> Candidates(Type propertyType, object? current) {
        Type type = Nullable.GetUnderlyingType(propertyType) ?? propertyType;
        if (type == typeof(bool)) {
            yield return !(current as bool? ?? false);
        } else if (type.IsEnum) {
            foreach (object value in Enum.GetValues(type)) {
                if (!Equals(value, current)) yield return value;
            }
        } else if (type == typeof(string)) {
            yield return "officeimo-contract";
            yield return "en-US";
            yield return "https://officeimo.com/contract/";
        } else if (type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(byte)
                   || type == typeof(double) || type == typeof(float) || type == typeof(decimal)) {
            foreach (int number in new[] { 7, 2, 1, 3, 64, 1000, 0 }) {
                object value = Convert.ChangeType(number, type, System.Globalization.CultureInfo.InvariantCulture);
                if (!Equals(value, current)) yield return value;
            }
        } else if (type == typeof(byte[])) {
            // A 16-byte key, the length the Crystal format key accepts.
            yield return Enumerable.Range(1, 16).Select(value => (byte)value).ToArray();
        } else if (type == typeof(TimeSpan)) {
            yield return TimeSpan.FromSeconds(7);
        } else if (type == typeof(char)) {
            foreach (char marker in new[] { '+', '*', '-' }) {
                if (!Equals(marker, current)) yield return marker;
            }
        } else {
            if (type.IsValueType && !type.IsPrimitive) {
                // A settings struct such as JsonReaderOptions: a default instance with its own settings changed.
                object changed = Activator.CreateInstance(type)!;
                Populate(changed, prefix: string.Empty, depth: 3, unset: []);
                if (!Equals(changed, current)) yield return changed;
            }
            foreach (object sample in SampleObjects(type, depth: 0)) {
                if (!ValueEquals(sample, current, 0)) yield return sample;
            }
        }
    }

    // Values for any other type: a static instance the type offers, a callback, an interface stand-in, or a new instance with its own settings changed.
    private static IEnumerable<object> SampleObjects(Type type, int depth) {
        foreach (Type owner in new[] { type, type.DeclaringType }.OfType<Type>()) {
            foreach (MemberInfo member in owner.GetMembers(BindingFlags.Public | BindingFlags.Static)) {
                object? value = member switch {
                    PropertyInfo property when property.GetIndexParameters().Length == 0 && type.IsAssignableFrom(property.PropertyType) => Read(() => property.GetValue(null)),
                    FieldInfo field when type.IsAssignableFrom(field.FieldType) => Read(() => field.GetValue(null)),
                    MethodInfo method when !method.IsGenericMethodDefinition && !method.IsSpecialName && type.IsAssignableFrom(method.ReturnType)
                        && Arguments(method.GetParameters(), depth) is { } arguments => Read(() => method.Invoke(null, arguments)),
                    _ => null
                };
                if (value != null) yield return value;
            }
        }
        if (typeof(Delegate).IsAssignableFrom(type)) {
            if (SampleDelegate(type) is { } callback) yield return callback;
            yield break;
        }
        if (type.IsInterface) {
            if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(IProgress<>)) {
                yield return Activator.CreateInstance(typeof(Progress<>).MakeGenericType(type.GetGenericArguments()))!;
            } else if (typeof(IEnumerable).IsAssignableFrom(type)) {
                if (SampleCollection(type, depth) is { } collection) yield return collection;
            } else {
                MethodInfo create = typeof(DispatchProxy).GetMethod(nameof(DispatchProxy.Create), 2, Type.EmptyTypes)!;
                yield return create.MakeGenericMethod(type, typeof(StandInProxy)).Invoke(null, null)!;
            }
            yield break;
        }
        IEnumerable<Type> concrete = type.IsAbstract
            ? type.Assembly.GetExportedTypes().Where(candidate => !candidate.IsAbstract && type.IsAssignableFrom(candidate))
            : [type];
        foreach (Type candidate in concrete) {
            if (NewSample(candidate, depth) is { } created) yield return created;
        }
        // Types that need real resources (font programs, ICC profiles) get an instance built without a constructor; only its identity is compared.
        if (!type.IsAbstract && !type.IsValueType && type.IsSealed) yield return RuntimeHelpers.GetUninitializedObject(type);
    }

    private static object?[]? Arguments(ParameterInfo[] parameters, int depth) {
        var arguments = new object?[parameters.Length];
        for (int index = 0; index < parameters.Length; index++) {
            Type type = Nullable.GetUnderlyingType(parameters[index].ParameterType) ?? parameters[index].ParameterType;
            if (type.IsByRef || type.IsPointer) return null;
            arguments[index] = Sample(type) ?? SimpleSample(type) ?? (type == typeof(byte[]) ? SampleFont.Value : null) ?? (depth < 2 && type != typeof(object) ? SampleObjects(type, depth + 1).FirstOrDefault() : null);
            if (arguments[index] == null) return null;
        }
        return arguments;
    }

    // A list or dictionary holding one sample item, for a collection-typed setting.
    private static object? SampleCollection(Type type, int depth) {
        Type[] arguments = type.IsGenericType ? type.GetGenericArguments() : [typeof(object)];
        Type concrete = arguments.Length == 2 ? typeof(Dictionary<,>).MakeGenericType(arguments) : typeof(List<>).MakeGenericType(arguments[0]);
        if (!type.IsAssignableFrom(concrete)) return null;
        object collection = Activator.CreateInstance(concrete)!;
        TryAddItem(collection, depth);
        return collection;
    }

    private static object? NewSample(Type type, int depth) {
        foreach (ConstructorInfo constructor in type.GetConstructors().OrderBy(constructor => constructor.GetParameters().Length)) {
            if (Arguments(constructor.GetParameters(), depth) is not { } arguments) continue;
            object? created = Read(() => constructor.Invoke(arguments));
            if (created == null) continue;
            if (!type.IsValueType) Populate(created, string.Empty, depth: 3, unset: []);
            return created;
        }
        return null;
    }

    // Byte arguments are usually font programs (embedded font families and fallback sets), so they get a small real TrueType font.
    private static readonly Lazy<byte[]> SampleFont = new(() =>
        File.ReadAllBytes(Path.Combine(RepositoryRoot(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "Indic", "LatinSharedMark.ttf")));

    private static object? SimpleSample(Type type) =>
        type == typeof(bool) ? true
        : type == typeof(double) ? 7d
        : type == typeof(float) ? 7f
        : type == typeof(long) ? 7L
        : null;

    private static object? Read(Func<object?> read) {
        try {
            return read();
        } catch (Exception exception) when (exception is TargetInvocationException or TargetException or ArgumentException or NotSupportedException or InvalidOperationException) {
            return null;
        }
    }

    // Stands in for an interface-typed setting such as a codec or a provider; the copy must keep the same instance.
    public class StandInProxy : DispatchProxy {
        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args) =>
            targetMethod?.Name == "Clone" ? this
            : targetMethod == null || targetMethod.ReturnType == typeof(void) || !targetMethod.ReturnType.IsValueType ? null : Activator.CreateInstance(targetMethod.ReturnType);
    }

    // Equal values, or two instances of the same type whose public settings match: a Clone() may share or deep-copy a setting object.
    private static bool ValueEquals(object? left, object? right, int depth) {
        if (Equals(left, right)) return true;
        if (left == null || right == null || left.GetType() != right.GetType() || depth > 3) return false;
        if (left is Delegate || left.GetType().IsValueType || left is string) return false;
        if (left is IEnumerable leftItems && right is IEnumerable rightItems) {
            object?[] a = leftItems.Cast<object?>().ToArray();
            object?[] b = rightItems.Cast<object?>().ToArray();
            return a.Length == b.Length && a.Zip(b, (x, y) => ValueEquals(x, y, depth + 1)).All(same => same);
        }
        PropertyInfo[] properties = PublicProperties(left.GetType()).Where(IsReadable).ToArray();
        if (properties.Length == 0) return false;
        return properties.All(property => ValueEquals(Read(() => property.GetValue(left)), Read(() => property.GetValue(right)), depth + 1));
    }

    // A callback of the property's own delegate type that returns the default value; the copy must keep the same instance.
    private static Delegate? SampleDelegate(Type type) {
        MethodInfo? invoke = type.GetMethod("Invoke");
        if (invoke == null) return null;
        ParameterExpression[] parameters = invoke.GetParameters().Select(parameter => Expression.Parameter(parameter.ParameterType, parameter.Name)).ToArray();
        return Expression.Lambda(type, Expression.Default(invoke.ReturnType), parameters).Compile();
    }

    private static bool TrySet(PropertyInfo property, object instance, object value) {
        try {
            property.SetValue(instance, value);
            return ValueEquals(property.GetValue(instance), value, 0) || property.PropertyType == typeof(string);
        } catch (TargetInvocationException) {
            return false;
        } catch (ArgumentException) {
            return false;
        }
    }

    // Read-only collections are snapshots the options type hands out; only a caller-mutable collection can be shared by mistake.
    private static bool IsCollection(object value) {
        if (value is string) return false;
        Type? face = CollectionInterface(value.GetType());
        return face != null && !(bool)face.GetProperty("IsReadOnly")!.GetValue(value)!;
    }

    private static Type? CollectionInterface(Type type) =>
        type.GetInterfaces().FirstOrDefault(face => face.IsGenericType && face.GetGenericTypeDefinition() == typeof(ICollection<>));

    // Adds one sample item to a list, set or dictionary through ICollection<T>.Add, so every collection kind is covered.
    private static void TryAddItem(object collection, int depth = 2) {
        Type face = CollectionInterface(collection.GetType())!;
        Type element = face.GetGenericArguments()[0];
        object? item;
        if (element.IsGenericType && element.GetGenericTypeDefinition() == typeof(KeyValuePair<,>)) {
            Type[] parts = element.GetGenericArguments();
            object? key = Sample(parts[0]);
            object? value = Sample(parts[1]);
            item = key == null || value == null ? null : Activator.CreateInstance(element, key, value);
        } else {
            item = Sample(element) ?? (depth < 2 ? SampleObjects(element, depth + 1).FirstOrDefault() : null);
        }
        if (item == null) return;
        try {
            face.GetMethod("Add")!.Invoke(collection, [item]);
        } catch (TargetInvocationException) {
            // A read-only or validating collection keeps its contents; there is nothing to compare.
        }
    }

    private static object? Sample(Type type) =>
        type == typeof(string) ? "officeimo-contract"
        : type.IsEnum ? Enum.GetValues(type).GetValue(0)
        : type == typeof(int) ? 7
        : null;

    private static bool SingleValueEnum(Type type) {
        Type underlying = Nullable.GetUnderlyingType(type) ?? type;
        return underlying.IsEnum && Enum.GetValues(underlying).Length < 2;
    }

    private static bool IsReadable(PropertyInfo property) => property.CanRead && property.GetIndexParameters().Length == 0;

    private static IEnumerable<PropertyInfo> PublicProperties(Type type) =>
        type.GetProperties(BindingFlags.Public | BindingFlags.Instance).Where(property => property.GetMethod is { IsPublic: true });

    private static bool IsNestedOptions(Type type) => type.IsClass && type.Name.EndsWith("Options", StringComparison.Ordinal);

    private static bool IsInitOnly(PropertyInfo property) =>
        property.SetMethod?.ReturnParameter.GetRequiredCustomModifiers().Contains(typeof(IsExternalInit)) == true;

    private static bool IsObjectOverride(MethodInfo method) =>
        method.GetBaseDefinition().DeclaringType == typeof(object);

    internal static IEnumerable<Type> OptionsTypes() => ShippedTypes().Where(type =>
        type.IsClass && !type.IsGenericTypeDefinition && ScopeName.IsMatch(type.Name) && !(type.IsAbstract && type.IsSealed));

    internal static IEnumerable<Type> ShippedTypes() {
        foreach (string path in Directory.EnumerateFiles(AppContext.BaseDirectory, "OfficeIMO*.dll")) {
            string name = Path.GetFileNameWithoutExtension(path);
            if (name.EndsWith(".Tests", StringComparison.Ordinal)) continue;
            foreach (Type type in Assembly.Load(new AssemblyName(name)).GetExportedTypes()) yield return type;
        }
    }

    private static HashSet<string> PendingTypes() =>
        new(File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "PendingOptionsTypes.txt"))
            .Select(line => line.Trim())
            .Where(line => line.Length > 0 && !line.StartsWith('#')), StringComparer.Ordinal);

    private static bool IsShippedLibrary(string projectPath) {
        if (!Path.GetFileName(projectPath).StartsWith("OfficeIMO", StringComparison.Ordinal)) return false;
        string project = File.ReadAllText(projectPath);
        return project.IndexOf("<IsPackable>false", StringComparison.OrdinalIgnoreCase) < 0
            && !Regex.IsMatch(project, "<OutputType>(Win)?Exe", RegexOptions.IgnoreCase)
            && project.IndexOf("Microsoft.NET.Test.Sdk", StringComparison.OrdinalIgnoreCase) < 0
            && project.IndexOf("<IsRoslynComponent>true", StringComparison.OrdinalIgnoreCase) < 0;
    }

    private static string RepositoryRoot() {
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory != null; directory = directory.Parent) {
            if (File.Exists(Path.Combine(directory.FullName, "OfficeIMO.slnx"))) return directory.FullName;
        }
        throw new InvalidOperationException("The repository root was not found above the test output.");
    }
}

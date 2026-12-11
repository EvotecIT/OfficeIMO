using System.Collections;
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
        "OfficeIMO.Drawing.OfficeImageExportOptions"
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

    internal static List<string> Violations(Type type) {
        var violations = new List<string>();
        bool derivable = DerivableBases.Contains(type.FullName!);

        if (!type.IsSealed && !derivable) violations.Add("must be sealed");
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
                if (IsReadable(property) && IsNestedOptions(property.PropertyType) && property.GetValue(instance) == null) {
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

        Populate(instance, depth: 0);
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
        foreach (string difference in Differences(instance, copy, prefix: string.Empty, depth: 0)) yield return difference;
    }

    // Gives every settable value a non-default value and every get-only collection an item, including inside nested options.
    private static void Populate(object instance, int depth) {
        foreach (PropertyInfo property in PublicProperties(instance.GetType())) {
            if (!IsReadable(property)) continue;
            if (property.SetMethod is { IsPublic: true } && !IsNestedOptions(property.PropertyType)) {
                object? current = property.GetValue(instance);
                foreach (object candidate in Candidates(property.PropertyType, current)) {
                    if (TrySet(property, instance, candidate)) break;
                }
            } else if (property.SetMethod is not { IsPublic: true } && property.GetValue(instance) is { } collection && IsCollection(collection)) {
                TryAddItem(collection);
            }
            if (depth < 3 && IsNestedOptions(property.PropertyType) && property.GetValue(instance) is { } nested) Populate(nested, depth + 1);
        }
    }

    // Compares the copy with the original after population, so two members that set the same state agree.
    private static IEnumerable<string> Differences(object original, object copy, string prefix, int depth) {
        foreach (PropertyInfo property in PublicProperties(original.GetType())) {
            if (!IsReadable(property)) continue;
            string name = prefix + property.Name;
            object? source = property.GetValue(original);
            object? copied = property.GetValue(copy);
            if (IsNestedOptions(property.PropertyType)) {
                if (source == null) continue;
                if (copied == null) yield return "Clone() drops the nested " + name;
                else if (ReferenceEquals(source, copied)) yield return "Clone() shares the nested " + name;
                else if (depth < 3) {
                    foreach (string difference in Differences(source, copied, name + ".", depth + 1)) yield return difference;
                }
            } else if (property.SetMethod is { IsPublic: true }) {
                if (IsScalar(property.PropertyType) && !Equals(source, copied)) yield return "Clone() drops " + name;
            } else if (source != null && IsCollection(source)) {
                if (copied == null || !SameItems(source, copied)) yield return "Clone() drops the items of " + name;
                else if (ReferenceEquals(source, copied)) yield return "Clone() shares the " + name + " collection";
            }
        }
    }

    private static bool SameItems(object source, object copied) {
        object?[] left = ((IEnumerable)source).Cast<object?>().ToArray();
        object?[] right = ((IEnumerable)copied).Cast<object?>().ToArray();
        if (left.Length != right.Length) return false;
        if (source is IList) return left.SequenceEqual(right);
        var remaining = right.ToList();
        foreach (object? item in left) {
            int index = remaining.FindIndex(candidate => Equals(candidate, item));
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
        } else if (type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(byte)
                   || type == typeof(double) || type == typeof(float) || type == typeof(decimal)) {
            foreach (int number in new[] { 7, 2, 1, 3, 64, 1000, 0 }) {
                object value = Convert.ChangeType(number, type, System.Globalization.CultureInfo.InvariantCulture);
                if (!Equals(value, current)) yield return value;
            }
        } else if (type == typeof(TimeSpan)) {
            yield return TimeSpan.FromSeconds(7);
        }
    }

    private static bool TrySet(PropertyInfo property, object instance, object value) {
        try {
            property.SetValue(instance, value);
            return Equals(property.GetValue(instance), value) || property.PropertyType == typeof(string);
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
    private static void TryAddItem(object collection) {
        Type face = CollectionInterface(collection.GetType())!;
        Type element = face.GetGenericArguments()[0];
        object? item;
        if (element.IsGenericType && element.GetGenericTypeDefinition() == typeof(KeyValuePair<,>)) {
            Type[] parts = element.GetGenericArguments();
            object? key = Sample(parts[0]);
            object? value = Sample(parts[1]);
            item = key == null || value == null ? null : Activator.CreateInstance(element, key, value);
        } else {
            item = Sample(element);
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

    private static bool IsScalar(Type type) {
        Type underlying = Nullable.GetUnderlyingType(type) ?? type;
        return underlying.IsPrimitive || underlying.IsEnum || underlying == typeof(string) || underlying == typeof(decimal) || underlying == typeof(TimeSpan);
    }

    private static bool IsReadable(PropertyInfo property) => property.CanRead && property.GetIndexParameters().Length == 0;

    private static IEnumerable<PropertyInfo> PublicProperties(Type type) =>
        type.GetProperties(BindingFlags.Public | BindingFlags.Instance).Where(property => property.GetMethod is { IsPublic: true });

    private static bool IsNestedOptions(Type type) => type.IsClass && type.Name.EndsWith("Options", StringComparison.Ordinal);

    private static bool IsInitOnly(PropertyInfo property) =>
        property.SetMethod?.ReturnParameter.GetRequiredCustomModifiers().Contains(typeof(IsExternalInit)) == true;

    private static bool IsObjectOverride(MethodInfo method) =>
        method.GetBaseDefinition().DeclaringType == typeof(object);

    internal static IEnumerable<Type> OptionsTypes() {
        foreach (string path in Directory.EnumerateFiles(AppContext.BaseDirectory, "OfficeIMO*.dll")) {
            string name = Path.GetFileNameWithoutExtension(path);
            if (name.EndsWith(".Tests", StringComparison.Ordinal)) continue;
            Assembly assembly = Assembly.Load(new AssemblyName(name));
            foreach (Type type in assembly.GetExportedTypes()) {
                if (type.IsClass && !type.IsGenericTypeDefinition && ScopeName.IsMatch(type.Name)
                    && !(type.IsAbstract && type.IsSealed)) {
                    yield return type;
                }
            }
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

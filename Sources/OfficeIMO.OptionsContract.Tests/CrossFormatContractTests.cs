using System.Reflection;
using System.Runtime.CompilerServices;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>Checks the operations that callers share across document engines and conversion packages.</summary>
public sealed class CrossFormatContractTests {
    [Fact]
    public void DocumentFactoriesAndAsyncReadersSupportTheCommonLifetime() {
        var failures = new List<string>();
        foreach (Type document in SaveContractTests.DocumentTypes()) {
            if (!typeof(IDisposable).IsAssignableFrom(document)) failures.Add($"{document} cannot be used with using");
            if (document.GetConstructors().Length != 0) failures.Add($"{document} exposes a constructor outside its factories");

            MethodInfo[] methods = document.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly);
            foreach (MethodInfo load in methods.Where(m => m.Name == "Load")) {
                Type[] signature = load.GetParameters().Select(p => p.ParameterType).ToArray();
                if (signature[0] != typeof(string) && signature[0] != typeof(Stream)) continue;
                MethodInfo? asyncLoad = methods.SingleOrDefault(m => m.Name == "LoadAsync"
                    && m.GetParameters().Select(p => p.ParameterType).SequenceEqual(signature));
                if (asyncLoad?.ReturnType != typeof(Task<>).MakeGenericType(document))
                    failures.Add($"{document}.Load({signature[0].Name}) needs a matching LoadAsync");
            }
        }
        Check(failures);
    }

    [Fact]
    public void PathFactoriesAlsoOfferACallerOwnedStreamWithTheSameOptions() {
        var documents = SaveContractTests.DocumentTypes();
        var factories = OptionsContractTests.ShippedTypes().Where(type => documents.Any(owner => owner.IsAssignableFrom(type)))
            .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly))
            .Where(method => method.Name == "Create" && method.ReturnType == method.DeclaringType).ToArray();
        foreach (MethodInfo path in factories.Where(method => method.GetParameters() is [{ ParameterType: var first, Name: "path" }, ..]
            && first == typeof(string) && method.GetParameters().Skip(1).All(p => p.IsOptional))) {
            var parameters = path.GetParameters();
            var signature = parameters.Select(p => p.ParameterType).ToArray();
            signature[0] = typeof(Stream);
            MethodInfo? factory = path.DeclaringType!.GetMethod("Create", signature);
            Assert.True(factory?.ReturnType == path.ReturnType, $"{path.DeclaringType} needs a matching stream factory");
            using var stream = new MemoryStream();
            var arguments = parameters.Select(p => p.DefaultValue).ToArray();
            arguments[0] = stream;
            using (var document = (IDisposable)factory!.Invoke(null, arguments)!) {
                Assert.True(stream.CanWrite);
            }
            Assert.True(stream.CanWrite);
        }
    }

    [Fact]
    public void ConversionWritersAndModelsShareTheirDestinationAndReportContracts() {
        var calls = OptionsContractTests.PublicMethods()
            .Where(m => !m.IsStatic || m.IsDefined(typeof(ExtensionAttribute), false))
            .Where(m => m.Name.StartsWith("To", StringComparison.Ordinal) || m.Name.StartsWith("SaveAs", StringComparison.Ordinal))
            .GroupBy(m => m.IsStatic ? m.GetParameters()[0].ParameterType : m.DeclaringType!);
        var failures = new List<string>();
        foreach (var source in calls) {
            var methods = source.ToLookup(m => m.Name);
            foreach (string target in methods.Select(g => g.Key)
                .Where(name => name.StartsWith("SaveAs", StringComparison.Ordinal) && name.Length > 6 && char.IsUpper(name[6]))
                .Select(name => name.EndsWith("Async", StringComparison.Ordinal) ? name[6..^5] : name[6..]).Distinct()) {
                string route = $"{source.Key.Name} to {target}";
                foreach (string suffix in new[] { "", "Async" }) {
                    bool async = suffix.Length != 0;
                    MethodInfo[] writers = methods["SaveAs" + target + suffix].ToArray();
                    MethodInfo[] models = methods["To" + target + suffix].ToArray();
                    if (async && writers.Length == 0 && models.Length == 0) continue;
                    if (writers.Length == 0) failures.Add($"{route} needs SaveAs{target}{suffix}");
                    if (methods["To" + target].Any() && models.Length != 1)
                        failures.Add($"{route} needs one unambiguous To{target}{suffix} overload");
                    var destinations = new HashSet<Type>();
                    foreach (MethodInfo writer in writers) {
                        ParameterInfo[] args = Arguments(writer);
                        if (!destinations.Add(args[0].ParameterType) || args[^1].ParameterType != typeof(CancellationToken)
                            || !typeof(OfficeConversionReport).IsAssignableFrom(ResultType(writer, async)))
                            failures.Add(OptionsContractTests.Describe(writer));
                    }
                    Type[] expected = target == "Images" ? [typeof(string)] : [typeof(string), typeof(Stream)];
                    if (!destinations.SetEquals(expected)) failures.Add($"{route} has inconsistent {suffix} save destinations");
                    foreach (MethodInfo model in models) {
                        Type result = ResultType(model, async);
                        if (async && !HasConversionResult(result)) failures.Add($"{route} needs an async result with its report");
                        if (writers.Any(writer => !Arguments(writer).Skip(1).Select(a => a.ParameterType)
                            .SequenceEqual(Arguments(model).Select(a => a.ParameterType))))
                            failures.Add($"{route} needs the same options and cancellation token on model and writer");
                    }
                }
            }
        }
        Check(failures);
    }

    [Fact]
    public void SharedFormattingUsesOneVocabularyAndUnambiguousEnumValues() {
        var failures = new List<string>();
        foreach (Type type in OptionsContractTests.ShippedTypes()) {
            if (type.IsEnum && Enum.GetValues(type).Cast<object>().Distinct().Count() != Enum.GetNames(type).Length)
                failures.Add($"{type} has multiple names for an enum value");
            foreach (PropertyInfo member in type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)) {
                Type value = Nullable.GetUnderlyingType(member.PropertyType) ?? member.PropertyType;
                if (value == typeof(OfficeTextBaseline) && member.Name != "Baseline")
                    failures.Add($"{type}.{member.Name} should expose Baseline");
                if (value == typeof(OfficeAlignment) && member.Name.EndsWith("Align", StringComparison.Ordinal))
                    failures.Add($"{type}.{member.Name} should use the Alignment suffix");
                if (member.Name == "LineSpacing" && type.Name.Contains("Paragraph", StringComparison.Ordinal)
                    && value != typeof(OfficeLineSpacing)
                    // RTF has an explicit automatic rule. The legacy Word reader exposes a physical measurement only.
                    && value != typeof(Rtf.RtfLineSpacing) && value != typeof(OfficeLength))
                    failures.Add($"{type}.{member.Name} has a format-specific spacing type");
                if (type.Name.Contains("Paragraph", StringComparison.Ordinal) && value == typeof(OfficeLength)
                    && member.Name is "SpaceBefore" or "SpaceAfter")
                    failures.Add($"{type}.{member.Name} should use SpacingBefore or SpacingAfter");
            }
        }
        Check(failures);
    }

    private static ParameterInfo[] Arguments(MethodInfo method) =>
        method.IsStatic ? method.GetParameters()[1..] : method.GetParameters();

    private static Type ResultType(MethodInfo method, bool async) {
        Type result = method.ReturnType;
        if (!async) return result;
        return result.IsGenericType && result.GetGenericTypeDefinition() == typeof(Task<>)
            ? result.GetGenericArguments()[0] : typeof(void);
    }

    private static bool HasConversionResult(Type? type) {
        for (; type != null; type = type.BaseType)
            if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(OfficeConversionResult<>)) return true;
        return false;
    }

    private static void Check(List<string> failures) =>
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
}

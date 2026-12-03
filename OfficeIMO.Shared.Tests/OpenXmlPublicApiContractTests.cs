using System.Reflection;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public class OpenXmlPublicApiContractTests {
    private static readonly string[] RequiredOpenXmlBackedAssemblies = {
        "OfficeIMO.Word",
        "OfficeIMO.Word.GoogleDocs",
        "OfficeIMO.Word.Html",
        "OfficeIMO.Word.Markdown",
        "OfficeIMO.Word.OpenDocument",
        "OfficeIMO.Word.Pdf",
        "OfficeIMO.Word.Rtf",
        "OfficeIMO.PowerPoint",
        "OfficeIMO.PowerPoint.GoogleSlides",
        "OfficeIMO.PowerPoint.Html",
        "OfficeIMO.PowerPoint.OpenDocument",
        "OfficeIMO.PowerPoint.Pdf",
        "OfficeIMO.Excel",
        "OfficeIMO.Excel.Csv",
        "OfficeIMO.Excel.GoogleSheets",
        "OfficeIMO.Excel.Html",
        "OfficeIMO.Excel.OpenDocument",
        "OfficeIMO.Excel.Pdf",
        "OfficeIMO.Markup.Word",
        "OfficeIMO.Markup.PowerPoint",
        "OfficeIMO.Markup.Excel",
        "OfficeIMO.Reader.Word",
        "OfficeIMO.Reader.PowerPoint",
        "OfficeIMO.Reader.Excel"
    };

    [Fact]
    public void PublicApisDoNotExposeOpenXmlSdkTypes() {
        var leaks = new List<string>();
        string[] assemblyNames = Directory.EnumerateFiles(AppContext.BaseDirectory, "OfficeIMO*.dll")
            .Select(path => AssemblyName.GetAssemblyName(path).Name)
            .Where(name => name != null && !name.EndsWith(".Tests", StringComparison.Ordinal))
            .Cast<string>()
            .Distinct(StringComparer.Ordinal)
            .OrderBy(name => name, StringComparer.Ordinal)
            .ToArray();

        foreach (string requiredAssembly in RequiredOpenXmlBackedAssemblies) {
            Assert.Contains(requiredAssembly, assemblyNames);
        }

        foreach (string assemblyName in assemblyNames) {
            Assembly assembly = Assembly.Load(new AssemblyName(assemblyName));
            foreach (Type type in assembly.GetExportedTypes()) {
                InspectTypeShape(type.BaseType, $"{type.FullName} base type", leaks);
                foreach (Type implementedInterface in type.GetInterfaces()) {
                    InspectTypeShape(implementedInterface, $"{type.FullName} interface", leaks);
                }

                foreach (ConstructorInfo constructor in type.GetConstructors(BindingFlags.Public | BindingFlags.Instance)) {
                    InspectParameters(constructor.GetParameters(), $"{type.FullName}.{constructor.Name}", leaks);
                }

                foreach (MethodInfo method in type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)) {
                    if (method.IsSpecialName) {
                        continue;
                    }

                    string member = $"{type.FullName}.{method.Name}";
                    InspectTypeShape(method.ReturnType, $"{member} return type", leaks);
                    InspectParameters(method.GetParameters(), member, leaks);
                    foreach (Type genericArgument in method.GetGenericArguments()) {
                        foreach (Type constraint in genericArgument.GetGenericParameterConstraints()) {
                            InspectTypeShape(constraint, $"{member} generic constraint", leaks);
                        }
                    }
                }

                foreach (PropertyInfo property in type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)) {
                    string member = $"{type.FullName}.{property.Name}";
                    InspectTypeShape(property.PropertyType, $"{member} property type", leaks);
                    InspectParameters(property.GetIndexParameters(), member, leaks);
                }

                foreach (FieldInfo field in type.GetFields(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)) {
                    InspectTypeShape(field.FieldType, $"{type.FullName}.{field.Name} field type", leaks);
                }

                foreach (EventInfo eventInfo in type.GetEvents(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)) {
                    InspectTypeShape(eventInfo.EventHandlerType, $"{type.FullName}.{eventInfo.Name} event type", leaks);
                }
            }
        }

        Assert.True(leaks.Count == 0,
            "OfficeIMO public APIs expose Open XML SDK types:" + Environment.NewLine +
            string.Join(Environment.NewLine, leaks.OrderBy(value => value, StringComparer.Ordinal)));
    }

    [Fact]
    public void OfficeEnumsRoundTripEveryOpenXmlToken() {
        string[] coreAssemblies = { "OfficeIMO.Word", "OfficeIMO.Excel" };
        var testedEnums = new List<string>();

        foreach (string assemblyName in coreAssemblies) {
            Assembly assembly = Assembly.Load(new AssemblyName(assemblyName));
            MethodInfo[] extensionMethods = assembly.GetTypes()
                .SelectMany(type => type.GetMethods(BindingFlags.Static | BindingFlags.NonPublic))
                .ToArray();
            MethodInfo[] forwardMappings = extensionMethods
                .Where(method => method.Name == "ToOpenXml" && method.GetParameters().Length == 1)
                .Where(method => method.GetParameters()[0].ParameterType.IsEnum)
                .Where(method => IsOpenXmlGeneratedValueStruct(method.ReturnType))
                .ToArray();

            foreach (MethodInfo forward in forwardMappings) {
                Type officeEnum = forward.GetParameters()[0].ParameterType;
                Type openXmlType = forward.ReturnType;
                MethodInfo? reverse = extensionMethods.SingleOrDefault(method =>
                    (method.Name == "ToOfficeEnum" || method.Name == "ToOfficeIMO") &&
                    method.ReturnType == officeEnum &&
                    method.GetParameters().Length == 1 &&
                    method.GetParameters()[0].ParameterType == openXmlType);
                Assert.True(reverse != null,
                    $"{assemblyName}.{officeEnum.Name} does not have a reverse OpenXML mapping.");

                Array values = Enum.GetValues(officeEnum);
                var serializedValues = new HashSet<object>();
                foreach (object value in values) {
                    object? serialized = forward.Invoke(null, new[] { value });
                    Assert.NotNull(serialized);
                    Assert.True(serializedValues.Add(serialized!),
                        $"{assemblyName}.{officeEnum.Name} maps more than one enum member to {serialized}.");
                    object? roundTrip = reverse!.Invoke(null, new[] { serialized });
                    Assert.Equal(value, roundTrip);
                }

                testedEnums.Add($"{assemblyName}.{officeEnum.Name}");
            }
        }

        // Bibliography now reads and writes tokens directly in the owned package.
        foreach (WordBibliographySourceType value in Enum.GetValues(typeof(WordBibliographySourceType))) {
            string expectedToken = value == WordBibliographySourceType.Miscellaneous ? "Misc" : value.ToString();
            string token = value.ToOpenXmlToken();
            Assert.Equal(expectedToken, token);
            Assert.True(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordBibliographySourceType parsed));
            Assert.Equal(value, parsed);
        }
        testedEnums.Add(typeof(WordBibliographySourceType).FullName!);

        // Excel reads and writes its tokens directly in its own package, without SDK value types.
        testedEnums.AddRange(AssertTokenMappingsRoundTrip("OfficeIMO.Excel", "OfficeIMO.Excel.ExcelOpenXmlValueTypeExtensions"));

        Assert.True(testedEnums.Count >= 68,
            $"Expected the generated and manual Word and Excel token mappings; found {testedEnums.Count}.");
    }

    [Fact]
    public void PowerPointEnumsRoundTripEverySerializedToken() =>
        Assert.NotEmpty(AssertTokenMappingsRoundTrip("OfficeIMO.PowerPoint", "OfficeIMO.PowerPoint.PowerPointOpenXmlValueTypeExtensions"));

    /// <summary>Round-trips every enum value through the owned token writer and parser of a mapping class.</summary>
    private static List<string> AssertTokenMappingsRoundTrip(string assemblyName, string mappingType) {
        Assembly assembly = Assembly.Load(new AssemblyName(assemblyName));
        Type mappings = assembly.GetType(mappingType, throwOnError: true)!;
        MethodInfo[] methods = mappings.GetMethods(BindingFlags.Static | BindingFlags.NonPublic);
        MethodInfo[] writers = methods.Where(method => {
            ParameterInfo[] parameters = method.GetParameters();
            return method.Name == "ToOpenXmlToken" && method.ReturnType == typeof(string) &&
                parameters.Length == 1 && parameters[0].ParameterType.IsEnum;
        }).ToArray();

        var tested = new List<string>();
        foreach (MethodInfo write in writers) {
            Type enumType = write.GetParameters()[0].ParameterType;
            MethodInfo parse = Assert.Single(methods, method => {
                ParameterInfo[] parameters = method.GetParameters();
                return method.Name == "TryParseOpenXmlValue" && method.ReturnType == typeof(bool) &&
                    parameters.Length == 2 && parameters[0].ParameterType == typeof(string) &&
                    parameters[1].IsOut && parameters[1].ParameterType.GetElementType() == enumType;
            });
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (object value in Enum.GetValues(enumType)) {
                string written = Assert.IsType<string>(write.Invoke(null, new[] { value }));
                Assert.True(seen.Add(written), $"{enumType.Name} serializes more than one value as {written}.");
                object?[] arguments = { written, null };
                Assert.True(Assert.IsType<bool>(parse.Invoke(null, arguments)));
                Assert.Equal(value, arguments[1]);
            }
            tested.Add($"{assemblyName}.{enumType.Name}");
        }
        return tested;
    }

    private static void InspectParameters(IEnumerable<ParameterInfo> parameters, string member, ICollection<string> leaks) {
        foreach (ParameterInfo parameter in parameters) {
            InspectTypeShape(parameter.ParameterType, $"{member} parameter '{parameter.Name}'", leaks);
        }
    }

    private static void InspectTypeShape(Type? type, string location, ICollection<string> leaks) {
        if (type is null || type.IsGenericParameter) return;

        if (IsOpenXmlSdkType(type)) {
            leaks.Add($"{location}: {type.FullName}");
            return;
        }

        if (type.HasElementType) {
            InspectTypeShape(type.GetElementType(), location, leaks);
        }

        if (type.IsGenericType) {
            foreach (Type argument in type.GetGenericArguments()) {
                InspectTypeShape(argument, location, leaks);
            }
        }
    }

    private static bool IsOpenXmlGeneratedValueStruct(Type type) =>
        type.IsValueType &&
        !type.IsEnum &&
        type.GetInterfaces().Any(implementedInterface =>
            implementedInterface.FullName == "DocumentFormat.OpenXml.IEnumValue");

    private static bool IsOpenXmlSdkType(Type type) =>
        type.Namespace?.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal) == true;
}

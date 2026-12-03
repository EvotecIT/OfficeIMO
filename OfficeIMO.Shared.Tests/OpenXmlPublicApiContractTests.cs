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
        // Word and Excel read and write their tokens directly in their own packages, without SDK value types.
        var testedEnums = new List<string>();
        testedEnums.AddRange(AssertTokenMappingsRoundTrip("OfficeIMO.Word", "OfficeIMO.Word.WordOpenXmlValueTypeExtensions"));
        testedEnums.AddRange(AssertTokenMappingsRoundTrip("OfficeIMO.Excel", "OfficeIMO.Excel.ExcelOpenXmlValueTypeExtensions"));

        Assert.Equal("Misc", WordBibliographySourceType.Miscellaneous.ToOpenXmlToken());
        Assert.True(testedEnums.Count >= 62,
            $"Expected the Word and Excel token mappings; found {testedEnums.Count}.");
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


    private static bool IsOpenXmlSdkType(Type type) =>
        type.Namespace?.StartsWith("DocumentFormat.OpenXml", StringComparison.Ordinal) == true;
}

using System.Reflection;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>Checks the naming rules that document models share across formats.</summary>
public sealed class ModelNamingContractTests {
    private const BindingFlags Declared = BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;

    [Fact]
    public void PayloadCopiesAreNamedToBytes() {
        // A copy of a payload is ToBytes(); GetBytes, ToArray, GetData and ReadBytes were the older spellings.
        // Keyed reads such as ReadBytes(uri) on a part store and a named member such as a review's GetImageBytes() are lookups, not copies of the object itself.
        string[] offenders = Members<MethodInfo>(static type => type.GetMethods(Declared))
            .Where(static method => method.ReturnType == typeof(byte[]) && OldPayloadNames.Contains(method.Name)
                && !method.GetParameters().Any(static parameter => parameter.ParameterType == typeof(string))
                && (method.Name != "GetImageBytes" || method.DeclaringType!.Name.EndsWith("Image", StringComparison.Ordinal)))
            .Select(Name).Distinct().Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Payload methods not named ToBytes:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));
    }

    [Fact]
    public void ContentIsAddedAtAnIndexWithTheAddMethod() {
        // AddX(..., int? index = null) covers positional inserts, so no type has InsertX next to AddX.
        // Collections keep the IList-style Add(item) and Insert(index, item) pair.
        string[] offenders = PublicTypes().Where(static type => !typeof(System.Collections.IEnumerable).IsAssignableFrom(type)).SelectMany(static type => {
                MethodInfo[] methods = type.GetMethods(Declared);
                var adds = new HashSet<string>(methods.Where(static method => method.Name.StartsWith("Add", StringComparison.Ordinal))
                    .Select(static method => method.Name.Substring(3)), StringComparer.Ordinal);
                return methods.Where(method => method.Name.StartsWith("Insert", StringComparison.Ordinal) && adds.Contains(method.Name.Substring(6)))
                    .Select(Name);
            })
            .Distinct().Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Insert methods next to an Add method:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));
    }

    [Fact]
    public void LinksAreAddedWithAddHyperlink() {
        string[] offenders = Members<MethodInfo>(static type => type.GetMethods(Declared))
            .Where(static method => method.Name is "AddLink" or "SetHyperlink" or "SetInternalLink" or "InsertHyperlink" && !IsFluentSwitch(method))
            .Select(Name).Distinct().Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Link methods not named AddHyperlink:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));

        // WordRefFieldFluent.InsertHyperlink(bool) sets the field's \h switch; it adds nothing.
        static bool IsFluentSwitch(MethodInfo method) => method.GetParameters().LastOrDefault()?.ParameterType == typeof(bool);
    }

    [Fact]
    public void DocumentPropertiesHaveOneTypePerFormat() {
        // Each format exposes its document properties as {Format}DocumentProperties; there is no separate *Metadata twin.
        string[] offenders = PublicTypes()
            .Where(static type => type.Name.EndsWith("DocumentMetadata", StringComparison.Ordinal) || type.Name.EndsWith("DocumentInfo", StringComparison.Ordinal) && HasPublicSetters(type))
            .Select(static type => type.FullName!).Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Document metadata types not named {Format}DocumentProperties:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));
    }

    [Theory]
    [InlineData(typeof(WordDocument))]
    [InlineData(typeof(ExcelDocument))]
    [InlineData(typeof(PowerPointDocument))]
    public void VbaProjectsShareOneSurface(Type document) {
        Assert.Equal(typeof(bool), document.GetProperty("HasVbaProject")!.PropertyType);
        Assert.Equal(typeof(OfficeVbaProject), Assert.Single(document.GetMethods(), static method => method.Name == "GetVbaProject").ReturnType);
        Assert.Single(document.GetMethods(), static method => method.Name == "SetVbaProject");
        Assert.Equal(new[] { new[] { typeof(byte[]) }, new[] { typeof(Stream), typeof(long) } },
            document.GetMethods().Where(static method => method.Name == "SetVbaProjectBytes")
                .OrderBy(static method => method.GetParameters().Length)
                .Select(static method => method.GetParameters().Select(static parameter => parameter.ParameterType).ToArray()));
        Assert.Equal(typeof(bool), Assert.Single(document.GetMethods(), static method => method.Name == "RemoveVbaProject").ReturnType);
        Assert.DoesNotContain(document.GetMethods(), static method => method.Name is "AddVbaProject" or "ReadVbaProject");
    }

    private static readonly HashSet<string> OldPayloadNames = new(StringComparer.Ordinal) { "GetBytes", "ToArray", "GetData", "ReadBytes", "GetFontData", "GetImageBytes", "GetRawData" };

    private static bool HasPublicSetters(Type type) =>
        type.GetProperties(BindingFlags.Public | BindingFlags.Instance).Any(static property => property.SetMethod is { IsPublic: true });

    private static string Name(MemberInfo member) => member.DeclaringType!.FullName + "." + member.Name;

    // Streams and byte buffers keep the framework's ToArray.
    private static IEnumerable<T> Members<T>(Func<Type, IEnumerable<T>> select) where T : MemberInfo =>
        PublicTypes().Where(static type => !typeof(Delegate).IsAssignableFrom(type) && !typeof(Stream).IsAssignableFrom(type)
            && !typeof(IEnumerable<byte>).IsAssignableFrom(type)).SelectMany(select);

    private static IEnumerable<Type> PublicTypes() =>
        Directory.EnumerateFiles(AppContext.BaseDirectory, "OfficeIMO.*.dll")
            .Where(static path => !Path.GetFileNameWithoutExtension(path).EndsWith(".Tests", StringComparison.Ordinal))
            .Select(static path => Assembly.Load(AssemblyName.GetAssemblyName(path)))
            .SelectMany(static assembly => assembly.GetExportedTypes());
}

using System.Reflection;
using System.Text.RegularExpressions;
using OfficeIMO.Html;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>Checks rules about public type names that apply to every shipped library.</summary>
public sealed class PublicTypeNameTests {
    // The shared import contracts, which belong to no single binary format.
    private const string SharedLegacyNamespace = "OfficeIMO.Legacy";

    [Fact]
    public void TopLevelTypesFromOnePackageCanBeImportedTogether() {
        // CLR names include generic arity. Nested names are scoped by the declaring type.
        var collisions = PublicTypes().Where(type => !type.IsNested)
            .GroupBy(type => (type.Assembly, type.Name))
            .Where(group => group.Count() > 1)
            .Select(group => string.Join(", ", group.Select(type => type.FullName))).ToArray();
        Assert.True(collisions.Length == 0, "Ambiguous public names:" + Environment.NewLine + string.Join(Environment.NewLine, collisions));
    }

    [Fact]
    public void BinaryFormatTypesAreNamedAfterTheirFormat() {
        // A type for a binary format belongs in OfficeIMO.<Format>.Legacy and carries the format's name, such as XlsChartSheet.
        string[] offenders = PublicTypes()
            .Where(static type => type.Name.StartsWith("Legacy", StringComparison.Ordinal) && type.Namespace != SharedLegacyNamespace)
            .Select(static type => type.FullName!).Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Public types named Legacy...:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));
    }

    [Fact]
    public void EveryLimitFailureUsesTheSharedException() {
        // Callers catch one type and tell limits apart by Owner and LimitName. OfficeIMO.Html.Core is the one exemption: it
        // must not reference any other package, so it has its own type, which OfficeIMO.Html converts to the shared one.
        Type[] limitExceptions = PublicTypes()
            .Where(static type => typeof(Exception).IsAssignableFrom(type) && Regex.IsMatch(type.Name, "Limit|Quota|Budget", RegexOptions.CultureInvariant))
            .OrderBy(static type => type.Name, StringComparer.Ordinal).ToArray();

        Assert.Equal([typeof(HtmlLimitExceededException), typeof(OfficeLimitExceededException)], limitExceptions);
    }

    [Fact]
    public void MethodsThatReturnTasksEndInAsync() {
        string[] offenders = PublicTypes().Where(static type => !typeof(Delegate).IsAssignableFrom(type))
            .SelectMany(static type => type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly))
            .Where(static method => !method.IsSpecialName && IsAwaitable(method.ReturnType) && !method.Name.EndsWith("Async", StringComparison.Ordinal))
            .Select(static method => method.DeclaringType!.FullName + "." + method.Name).Distinct().Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Methods that return a task without the Async suffix:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));

        static bool IsAwaitable(Type type) => typeof(Task).IsAssignableFrom(type) || type == typeof(ValueTask)
            || type.IsGenericType && type.GetGenericTypeDefinition() == typeof(ValueTask<>);
    }

    [Fact]
    public void BinaryPayloadsAreNotNamedData() {
        // A live payload has ToBytes and OpenRead; a read-only one has Bytes. TnefAttribute mirrors the fields of a TNEF record.
        string[] payloads = PublicTypes().Where(static type => IsBinary(type.GetProperty("Data", BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)?.PropertyType))
            .Select(static type => type.FullName!).ToArray();

        Assert.Equal(["OfficeIMO.Email.TnefAttribute"], payloads);

        static bool IsBinary(Type? type) => type == typeof(byte[]) || type == typeof(ReadOnlyMemory<byte>) || type == typeof(Memory<byte>);
    }

    [Fact]
    public void FlagsEnumsHavePluralNames() {
        // A flags value is a set. Names that copy a file-format value or already read as a set or mass noun are exempt.
        string[] offenders = PublicTypes()
            .Where(static type => type.IsEnum && type.IsDefined(typeof(FlagsAttribute), inherit: false))
            .Where(static type => !type.Name.EndsWith("s", StringComparison.Ordinal) && !type.Name.EndsWith("Content", StringComparison.Ordinal)
                && !type.Name.EndsWith("Evidence", StringComparison.Ordinal) && !SingularFlagsEnums.Contains(type.FullName!))
            .Select(static type => type.FullName!).Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Flags enums with singular names:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));
    }

    [Fact]
    public void ResultsReportsAndDiagnosticsCannotBeChangedByCallers() {
        // The reader envelope and OCR engine output stay editable, because the pipeline edits them after a provider returns them.
        string[] offenders = PublicTypes()
            .Where(static type => type.IsClass && Regex.IsMatch(type.Name, "(Result|Report|Diagnostic|Summary)(`\\d+)?$", RegexOptions.CultureInvariant)
                && !EditableResults.Contains(type.FullName!))
            .SelectMany(static type => type.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
                .Where(static property => property.SetMethod is { IsPublic: true } setter && !IsInitOnly(setter))
                .Select(property => type.FullName + "." + property.Name))
            .Order(StringComparer.Ordinal).ToArray();

        Assert.True(offenders.Length == 0, "Public setters on results, reports or diagnostics:" + Environment.NewLine + string.Join(Environment.NewLine, offenders));

        static bool IsInitOnly(MethodInfo setter) => setter.ReturnParameter.GetRequiredCustomModifiers()
            .Any(static modifier => modifier.FullName == "System.Runtime.CompilerServices.IsExternalInit");
    }

    private static readonly HashSet<string> SingularFlagsEnums = new(StringComparer.Ordinal) {
        "OfficeIMO.Drawing.OfficeFontStyle",
        "OfficeIMO.OpenDocument.OdfImageMirror",
        "OfficeIMO.Visio.VisioPlacementFlip",
        "OfficeIMO.Pdf.PdfImpositionSourceFeatureLoss",
        "OfficeIMO.Pdf.PdfRedactionCleanupScope"
    };

    private static readonly HashSet<string> EditableResults = new(StringComparer.Ordinal) {
        "OfficeIMO.Reader.OfficeDocumentReadResult",
        "OfficeIMO.Reader.OfficeDocumentNestedResult",
        "OfficeIMO.Ocr.OcrResult"
    };

    private static IEnumerable<Type> PublicTypes() =>
        Directory.EnumerateFiles(AppContext.BaseDirectory, "OfficeIMO.*.dll")
            .Where(static path => !Path.GetFileNameWithoutExtension(path).EndsWith(".Tests", StringComparison.Ordinal))
            .Select(static path => Assembly.Load(AssemblyName.GetAssemblyName(path)))
            .SelectMany(static assembly => assembly.GetExportedTypes());
}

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

    private static IEnumerable<Type> PublicTypes() =>
        Directory.EnumerateFiles(AppContext.BaseDirectory, "OfficeIMO.*.dll")
            .Where(static path => !Path.GetFileNameWithoutExtension(path).EndsWith(".Tests", StringComparison.Ordinal))
            .Select(static path => Assembly.Load(AssemblyName.GetAssemblyName(path)))
            .SelectMany(static assembly => assembly.GetExportedTypes());
}

using System.Reflection;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>
/// Checks the shape of the entry points that create, load, save, read and write documents, described under
/// "Entry points" in Docs/officeimo.api-design.md, so a new format or overload can't drift from it.
/// </summary>
public sealed class EntryPointContractTests {
    // Factories that build a document from content rather than starting an empty one, so they have no destination to bind
    // and their first argument is the content.
    private static readonly HashSet<string> ContentFactories = new(StringComparer.Ordinal) {
        // MHTML wraps HTML text that is already complete.
        "OfficeIMO.Mhtml.MhtmlDocument",
        // An invoice PDF is rendered from an invoice and the contract it must satisfy.
        "OfficeIMO.Invoicing.Pdf.PdfInvoiceDocument",
        // A stencil gallery is generated from a stencil catalog.
        "OfficeIMO.Visio.Stencils.VisioStencilGalleryDocument"
    };

    // Access create options still inherit PersistenceMode and reject SaveOnDispose; moving them off the base is pending.
    private static readonly HashSet<string> PendingPersistence = new(StringComparer.Ordinal) { "OfficeIMO.Access.AccessDocument" };

    [Fact]
    public void DocumentFactoriesTakeTheirCreateOptions() {
        var failures = new List<string>();
        foreach (MethodInfo create in DocumentFactories()) {
            ParameterInfo[] parameters = create.GetParameters();
            ParameterInfo? options = parameters.LastOrDefault();
            if (options == null || !options.ParameterType.Name.EndsWith("CreateOptions", StringComparison.Ordinal) || !options.IsOptional) {
                failures.Add(OptionsContractTests.Describe(create) + " needs an optional *CreateOptions last parameter");
                continue;
            }
            if (typeof(OfficeCreateOptions).IsAssignableFrom(options.ParameterType)
                && !typeof(IAsyncDisposable).IsAssignableFrom(create.ReturnType) && !PendingPersistence.Contains(create.ReturnType.FullName!)) {
                failures.Add(OptionsContractTests.Describe(create) + " inherits PersistenceMode but cannot save on dispose");
            }
        }
        foreach (IGrouping<Type, MethodInfo> document in DocumentFactories().GroupBy(create => create.ReturnType)) {
            if (ContentFactories.Contains(document.Key.FullName!)) continue;
            if (!document.Any(create => create.GetParameters().Length == 1)) failures.Add(document.Key + " needs Create(options) for an in-memory document");
            if (document.Select(create => create.GetParameters().Last().ParameterType).Distinct().Count() != 1)
                failures.Add(document.Key + " takes different options in its Create overloads");
        }
        Check(failures);
    }

    [Fact]
    public void LoadsReadFromAPathStreamOrMemory() {
        var sources = new HashSet<Type> { typeof(string), typeof(Stream), typeof(ReadOnlyMemory<byte>) };
        string[] failures = OptionsContractTests.PublicMethods()
            .Where(method => method.IsStatic && (method.Name is "Load" or "LoadAsync" or "OpenReader" or "OpenReaderAsync"))
            .Where(method => method.GetParameters().FirstOrDefault()?.ParameterType is not { } first || !sources.Contains(first) && first != typeof(TextReader))
            .Select(OptionsContractTests.Describe)
            .ToArray();
        Assert.True(failures.Length == 0, "Loads take a path, stream or memory; download a URI first:\n" + string.Join("\n", failures));
    }

    [Fact]
    public void EverySaveReturnsAReport() {
        string[] failures = OptionsContractTests.PublicMethods()
            .Where(method => !method.IsStatic && (method.Name is "Save" or "SaveAsync"))
            .Where(method => !typeof(OfficeConversionReport).IsAssignableFrom(Unwrap(method.ReturnType)))
            .Select(OptionsContractTests.Describe)
            .ToArray();
        Assert.True(failures.Length == 0, "Save returns OfficeConversionReport:\n" + string.Join("\n", failures));
    }

    [Fact]
    public void StreamOwnershipAndThemesAreOptionsNotParameters() {
        IEnumerable<MethodBase> members = OptionsContractTests.ShippedTypes()
            .SelectMany(type => type.GetConstructors().Cast<MethodBase>()
                .Concat(type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly)));
        string[] failures = members
            .Where(member => member.GetParameters().Any(parameter => parameter.Name == "leaveOpen"
                || parameter.ParameterType == typeof(OfficeTheme) && IsFactory(member)))
            .Select(member => member.DeclaringType!.FullName + "." + member.Name)
            .Distinct()
            .ToArray();
        Assert.True(failures.Length == 0, "Put LeaveOpen and Theme on the writer or reader options:\n" + string.Join("\n", failures));
    }

    private static bool IsFactory(MethodBase member) =>
        member.Name is "CreateWriter" or "OpenReader"
        || (member is ConstructorInfo || member.Name is "Create" or "Open")
            && (member.DeclaringType!.Name.EndsWith("Writer", StringComparison.Ordinal) || member.DeclaringType.Name.EndsWith("Reader", StringComparison.Ordinal));

    private static IEnumerable<MethodInfo> DocumentFactories() {
        HashSet<Type> documents = SaveContractTests.DocumentTypes().ToHashSet();
        return OptionsContractTests.PublicMethods()
            .Where(method => method.IsStatic && method.Name == "Create" && method.ReturnType == method.DeclaringType)
            .Where(method => documents.Contains(method.ReturnType) || typeof(IOfficeDocument).IsAssignableFrom(method.ReturnType));
    }

    private static Type Unwrap(Type type) =>
        type.IsGenericType && (type.GetGenericTypeDefinition() == typeof(Task<>) || type.GetGenericTypeDefinition() == typeof(ValueTask<>))
            ? type.GetGenericArguments()[0]
            : type;

    private static void Check(List<string> failures) =>
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
}

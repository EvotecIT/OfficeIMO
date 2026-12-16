using System.Reflection;

namespace OfficeIMO.OptionsContract.Tests;

/// <summary>Checks that every public document type saves the same way, so a new format can't miss a piece.</summary>
public sealed class SaveContractTests {
    // Types with a Save method that aren't documents. Each writes finished content that was already checked, so there are
    // no save settings to choose and nothing left to lose.
    private static readonly HashSet<string> NotDocuments = new(StringComparer.Ordinal) {
        // Finished results of an export or conversion.
        "OfficeIMO.OfficeImageExportResult",
        "OfficeIMO.Html.HtmlRenderArchiveResult",
        // One payload taken out of a document, written as stored.
        "OfficeIMO.Excel.ExcelMacroProject",
        "OfficeIMO.Visio.Stencils.VisioStencilPreviewImageData",
        "OfficeIMO.Word.WordEmbeddedDocument",
        "OfficeIMO.Word.WordImage",
        "OfficeIMO.Word.WordVbaProject",
        // Settings, a run log and a stencil index, stored as JSON.
        "OfficeIMO.OfficeBatchOptions",
        "OfficeIMO.OfficeBatchReport",
        "OfficeIMO.Visio.Stencils.VisioStencilCatalog",
        // Pixel buffers encoded to a chosen raster format; the format, not save settings, decides the output.
        "OfficeIMO.Drawing.OfficeRasterImage",
        "OfficeIMO.Drawing.OfficeRasterFrames",
        // An editing view over a parsed syntax tree with no source file; it saves to a named path or stream.
        "OfficeIMO.Rtf.RtfLosslessEditor",
        // A book project saves its publication as EPUB through the EPUB writer's own options; the project itself is
        // stored with ToProjectBytes and has no source file.
        "OfficeIMO.Workflows.BookProject"
    };

    [Fact]
    public void DocumentsShareOneSaveContract() {
        Type[] documents = DocumentTypes();

        string[] failures = documents.SelectMany(type => Violations(type).Select(violation => type.FullName + ": " + violation)).ToArray();

        Type[] saving = OptionsContractTests.ShippedTypes().Where(type => Methods(type, "Save").Length > 0).ToArray();
        Assert.Empty(NotDocuments.Except(saving.Select(type => type.FullName!)));
        Assert.True(documents.Length > 25, "The document scan found too few types to be trusted.");
        Assert.True(failures.Length == 0, "Documents break the save contract:\n" + string.Join("\n", failures));
    }

    internal static Type[] DocumentTypes() => OptionsContractTests.ShippedTypes()
        .Where(type => type.IsClass && !(type.IsAbstract && type.IsSealed))
        .Where(type => Methods(type, "Save").Length + Methods(type, "SaveAsync").Length > 0 && !NotDocuments.Contains(type.FullName!))
        .ToArray();

    private static IEnumerable<string> Violations(Type type) {
        Type? options = null;
        foreach (string name in new[] { "Save", "SaveAsync" }) {
            MethodInfo[] methods = Methods(type, name);
            foreach (Type? target in new[] { null, typeof(string), typeof(Stream) }) {
                string shape = name + "(" + (target == null ? "" : target.Name.ToLowerInvariant() + ", ") + "options, cancellationToken)";
                MethodInfo? method = methods.SingleOrDefault(candidate => TargetOf(candidate) == target && IsShape(candidate, target));
                if (method == null) {
                    yield return "needs " + shape;
                    continue;
                }
                ParameterInfo[] parameters = method.GetParameters();
                if (target != null && parameters[0].Name != (target == typeof(string) ? "path" : "stream")) yield return shape + " names its target " + parameters[0].Name;
                Type report = name == "Save" ? method.ReturnType
                    : method.ReturnType.IsGenericType && method.ReturnType.GetGenericTypeDefinition() == typeof(Task<>) ? method.ReturnType.GetGenericArguments()[0] : typeof(void);
                if (!typeof(OfficeConversionReport).IsAssignableFrom(report)) yield return shape + " returns no report";
                Type current = parameters[target == null ? 0 : 1].ParameterType;
                options ??= current;
                if (current != options) yield return shape + " takes " + current.Name + " where another save takes " + options.Name;
            }
            foreach (MethodInfo extra in methods.Where(candidate => !IsShape(candidate, TargetOf(candidate)))) yield return "has another save, " + extra;
        }
        if (options != null && !options.Name.EndsWith("SaveOptions", StringComparison.Ordinal)) yield return "names its save settings " + options.Name;
        if (!Methods(type, "ToBytes").Any(method => method.ReturnType == typeof(byte[]) && IsShape(method, null) && method.GetParameters()[0].ParameterType == options)) {
            yield return "needs ToBytes(options, cancellationToken)";
        }
        if (type.GetProperty("FilePath", BindingFlags.Public | BindingFlags.Instance)?.PropertyType != typeof(string)) yield return "needs FilePath";
    }

    private static Type? TargetOf(MethodInfo method) {
        Type? first = method.GetParameters().FirstOrDefault()?.ParameterType;
        return first == typeof(string) || first == typeof(Stream) ? first : null;
    }

    private static bool IsShape(MethodInfo method, Type? target) {
        ParameterInfo[] parameters = method.GetParameters();
        int start = target == null ? 0 : 1;
        return parameters.Length == start + 2
            && typeof(OfficeOutputOptions).IsAssignableFrom(parameters[start].ParameterType) && parameters[start].HasDefaultValue
            && parameters[start + 1].ParameterType == typeof(CancellationToken) && parameters[start + 1].HasDefaultValue;
    }

    private static MethodInfo[] Methods(Type type, string name) =>
        type.GetMethods(BindingFlags.Public | BindingFlags.Instance).Where(method => method.Name == name).ToArray();
}

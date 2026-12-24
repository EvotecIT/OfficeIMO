using System.Collections;
using System.Management.Automation;
using System.Reflection;
using OfficeIMO;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services;

/// <summary>Routes PowerShell option values to existing adapter-owned option properties.</summary>
internal static partial class OfficeConversionOptionBinding {
    /// <summary>Overrides themes on captured options for the executable native document-creation routes.</summary>
    internal static void ApplyTheme(OfficeConversionOptions options, OfficeThemeInput input,
        IReadOnlyList<OfficeConversionCapability> routes) {
        bool wordMarkdown = routes.Any(route => route.Id == "markdown-docx");
        bool wordHtml = routes.Any(route => route.Id == "html-docx");
        bool powerPointMarkdown = routes.Any(route => route.Id == "markdown-pptx");
        if (!wordMarkdown && !wordHtml && !powerPointMarkdown)
            throw new PSArgumentException("Theme requires a selected Markdown to Word/PowerPoint or HTML to Word creation route.");
        OfficeTheme theme = input.Resolve(OfficeTheme.FromDocument);
        if (wordMarkdown) {
            options.MarkdownWord ??= new OfficeIMO.Word.Markdown.MarkdownWordExportOptions();
            options.MarkdownWord.Theme = OfficeIMO.Markdown.MarkdownVisualTheme.FromOfficeTheme(theme);
        }
        if (wordHtml) {
            options.HtmlWord ??= new OfficeIMO.Word.Html.HtmlWordExportOptions();
            options.HtmlWord.Theme = theme;
        }
        if (powerPointMarkdown) {
            options.RouteOptions ??= new OfficeWorkflowRouteOptions();
            if (options.RouteOptions is not OfficeWorkflowRouteOptions settings)
                throw new PSArgumentException("Markdown to PowerPoint requires OfficeWorkflowRouteOptions.");
            settings.MarkdownPowerPoint ??= new MarkdownPowerPointExportOptions();
            settings.MarkdownPowerPoint.Theme = theme;
        }
    }

    internal static OfficeConversionOptions Capture(EngineIntrinsics engine, object[]? values,
        IReadOnlyList<OfficeConversionCapability> routes) {
        var result = new OfficeConversionOptions();
        foreach (object? item in values ?? Array.Empty<object>()) {
            object? value = Unwrap(item);
            if (value is OfficeConversionOptions options) {
                if (values!.Length != 1) throw new PSArgumentException("A complete OfficeConversionOptions object cannot be combined with other option values.");
                return options.Clone();
            }
            Apply(engine, result, value, routes, sharedCulture: true);
            result = result.Clone();
        }
        return result.Clone();
    }

    private static void Apply(EngineIntrinsics engine, OfficeConversionOptions destination, object? value,
        IReadOnlyList<OfficeConversionCapability> routes, bool sharedCulture) {
        if (value is IDictionary dictionary && IsFormatDictionary(dictionary)) {
            foreach (DictionaryEntry entry in dictionary) {
                var format = OfficeFormatSelection.Parse((string)entry.Key)!;
                var selected = routes.Where(route => route.SourceExtensions.Any(format.Matches)).ToArray();
                if (selected.Length == 0) throw new PSArgumentException("No selected conversion route uses source format '" + entry.Key + "'.");
                Apply(engine, destination, Unwrap(entry.Value), selected, sharedCulture: false);
            }
            return;
        }
        if (value is IDictionary flat && (value = ApplyConversionSettings(destination, flat, sharedCulture)) == null) return;
        OfficeOptionPropertyBinding.Apply(engine, value, GetSlots(destination, routes).ToArray());
    }

    // Conversion-wide switches and limits, such as CompressPdfOutput, sit on OfficeConversionOptions itself rather than on a
    // format's options, so a flat table sets them directly. Culture is one of them unless the table belongs to one source format.
    // Returns the keys left for the format options, or null when none are.
    private static IDictionary? ApplyConversionSettings(OfficeConversionOptions destination, IDictionary values, bool sharedCulture) {
        var remaining = new Hashtable(StringComparer.OrdinalIgnoreCase);
        foreach (DictionaryEntry entry in values) {
            if (sharedCulture && entry.Key is string name && name.Equals(nameof(OfficeOutputOptions.Culture), StringComparison.OrdinalIgnoreCase)) {
                object? culture = Unwrap(entry.Value);
                destination.Culture = culture == null ? null : LanguagePrimitives.ConvertTo<System.Globalization.CultureInfo>(culture);
                continue;
            }
            PropertyInfo? property = entry.Key is string key ? typeof(OfficeConversionOptions).GetProperty(key,
                BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase | BindingFlags.DeclaredOnly) : null;
            if (property?.SetMethod?.IsPublic == true && property.PropertyType.IsValueType)
                property.SetValue(destination, LanguagePrimitives.ConvertTo(Unwrap(entry.Value), property.PropertyType, System.Globalization.CultureInfo.InvariantCulture));
            else remaining[entry.Key] = entry.Value;
        }
        return remaining.Count == 0 && values.Count > 0 ? null : remaining;
    }

    private static bool IsFormatDictionary(IDictionary dictionary) => dictionary.Count > 0 &&
        dictionary.Keys.Cast<object>().All(key => key is string text && OfficeFormatSelection.TryParse(text, out _));

    private static IEnumerable<(object Owner, PropertyInfo Property)> GetSlots(OfficeConversionOptions options,
        IReadOnlyList<OfficeConversionCapability> routes) {
        // ForRoute is the engine's canonical applicability policy. Sentinel objects ask that policy which typed slots survive.
        var candidates = typeof(OfficeConversionOptions).GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.SetMethod?.IsPublic == true && property.PropertyType.IsClass &&
                property.PropertyType != typeof(string) && property.PropertyType.GetConstructor(Type.EmptyTypes) != null).ToArray();
        var populated = new OfficeConversionOptions();
        foreach (var property in candidates) property.SetValue(populated, Activator.CreateInstance(property.PropertyType));
        var accepted = new HashSet<string>(StringComparer.Ordinal);
        foreach (var route in routes) {
            var selected = populated.ForRoute(route.Id);
            foreach (var property in candidates) if (property.GetValue(selected) != null) accepted.Add(property.Name);
        }
        foreach (var property in candidates.Where(property => accepted.Contains(property.Name)))
            yield return (options, property);
        // ForRoute clears RouteOptions for built-in routes, so a sentinel tells registered routes apart.
        var probe = new OfficeConversionOptions { RouteOptions = new OfficeWorkflowRouteOptions() };
        var registered = routes.Where(route => probe.ForRoute(route.Id).RouteOptions != null).ToArray();
        if (registered.Length == 0) yield break;
        options.RouteOptions ??= new OfficeWorkflowRouteOptions();
        if (options.RouteOptions is not OfficeWorkflowRouteOptions settings) yield break;
        var properties = typeof(OfficeWorkflowRouteOptions).GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.SetMethod?.IsPublic == true && property.PropertyType.IsClass &&
                property.PropertyType != typeof(string) && property.PropertyType.GetConstructor(Type.EmptyTypes) != null).ToArray();
        var populatedSettings = new OfficeWorkflowRouteOptions();
        foreach (var property in properties) property.SetValue(populatedSettings, Activator.CreateInstance(property.PropertyType));
        var acceptedSettings = new HashSet<string>(StringComparer.Ordinal);
        foreach (var route in registered) {
            var selected = populatedSettings.ForRoute(route.Id);
            foreach (var property in properties)
                if (property.GetValue(selected) != null) acceptedSettings.Add(property.Name);
        }
        foreach (var property in properties.Where(property => acceptedSettings.Contains(property.Name)))
            yield return (settings, property);
    }

    private static object? Unwrap(object? value) {
        while (value is PSObject wrapped && !ReferenceEquals(value, wrapped.BaseObject)) value = wrapped.BaseObject;
        return value;
    }
}

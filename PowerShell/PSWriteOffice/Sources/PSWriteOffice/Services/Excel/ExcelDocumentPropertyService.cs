using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Models.Excel;

namespace PSWriteOffice.Services.Excel;

internal static class ExcelDocumentPropertyService
{
    private static readonly IReadOnlyDictionary<string, Func<OfficeDocumentProperties, object?>> BuiltInReaders =
        new Dictionary<string, Func<OfficeDocumentProperties, object?>>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = properties => properties.Title,
            ["Subject"] = properties => properties.Subject,
            ["Creator"] = properties => properties.Author,
            ["Author"] = properties => properties.Author,
            ["Keywords"] = properties => properties.Keywords,
            ["Description"] = properties => properties.Description,
            ["Category"] = properties => properties.Category,
            ["Revision"] = properties => properties.Revision,
            ["LastModifiedBy"] = properties => properties.LastModifiedBy,
            ["Version"] = properties => properties.Version,
            ["Created"] = properties => properties.Created,
            ["Modified"] = properties => properties.Modified,
            ["LastPrinted"] = properties => properties.LastPrinted
        };

    private static readonly IReadOnlyDictionary<string, Action<OfficeDocumentProperties, object?>> BuiltInWriters =
        new Dictionary<string, Action<OfficeDocumentProperties, object?>>(StringComparer.OrdinalIgnoreCase)
        {
            ["Title"] = (properties, value) => properties.Title = ConvertToString(value),
            ["Subject"] = (properties, value) => properties.Subject = ConvertToString(value),
            ["Creator"] = (properties, value) => properties.Author = ConvertToString(value),
            ["Author"] = (properties, value) => properties.Author = ConvertToString(value),
            ["Keywords"] = (properties, value) => properties.Keywords = ConvertToString(value),
            ["Description"] = (properties, value) => properties.Description = ConvertToString(value),
            ["Category"] = (properties, value) => properties.Category = ConvertToString(value),
            ["Revision"] = (properties, value) => properties.Revision = ConvertToString(value),
            ["LastModifiedBy"] = (properties, value) => properties.LastModifiedBy = ConvertToString(value),
            ["Version"] = (properties, value) => properties.Version = ConvertToString(value),
            ["Created"] = (properties, value) => properties.Created = ConvertToDateTime(value),
            ["Modified"] = (properties, value) => properties.Modified = ConvertToDateTime(value),
            ["LastPrinted"] = (properties, value) => properties.LastPrinted = ConvertToDateTime(value)
        };

    private static readonly IReadOnlyDictionary<string, Func<ExcelApplicationProperties, object?>> ApplicationReaders =
        new Dictionary<string, Func<ExcelApplicationProperties, object?>>(StringComparer.OrdinalIgnoreCase)
        {
            ["Company"] = properties => properties.Company,
            ["Manager"] = properties => properties.Manager,
            ["ApplicationName"] = properties => properties.ApplicationName,
            ["Application"] = properties => properties.ApplicationName
        };

    private static readonly IReadOnlyDictionary<string, Action<ExcelApplicationProperties, object?>> ApplicationWriters =
        new Dictionary<string, Action<ExcelApplicationProperties, object?>>(StringComparer.OrdinalIgnoreCase)
        {
            ["Company"] = (properties, value) => properties.Company = ConvertToString(value) ?? string.Empty,
            ["Manager"] = (properties, value) => properties.Manager = ConvertToString(value) ?? string.Empty,
            ["ApplicationName"] = (properties, value) => properties.ApplicationName = ConvertToString(value) ?? string.Empty,
            ["Application"] = (properties, value) => properties.ApplicationName = ConvertToString(value) ?? string.Empty
        };

    public static IEnumerable<ExcelDocumentPropertyInfo> GetProperties(ExcelDocument document, bool includeBuiltIn, bool includeApplication, bool includeCustom)
    {
        if (includeBuiltIn)
        {
            foreach (var property in BuiltInReaders)
            {
                var value = property.Value(document.Properties);
                yield return new ExcelDocumentPropertyInfo(property.Key, "BuiltIn", value, value?.GetType().FullName);
            }
        }

        if (includeApplication)
        {
            foreach (var property in ApplicationReaders)
            {
                var value = property.Value(document.ApplicationProperties);
                yield return new ExcelDocumentPropertyInfo(property.Key, "Application", value, value?.GetType().FullName);
            }
        }

        if (includeCustom)
        {
            foreach (var property in document.CustomProperties)
            {
                var value = property.Value.Value;
                yield return new ExcelDocumentPropertyInfo(
                    property.Key,
                    "Custom",
                    value,
                    value?.GetType().FullName,
                    property.Value.PropertyType.ToString());
            }
        }
    }

    public static void SetProperty(ExcelDocument document, string name, object? value, bool custom = false)
    {
        if (custom)
        {
            document.CustomProperties.Set(name, UnwrapValue(value) is { } customValue ? OfficeCustomProperty.FromValue(customValue) : new OfficeCustomProperty(string.Empty));
            return;
        }

        if (BuiltInWriters.TryGetValue(name, out var builtInWriter))
        {
            builtInWriter(document.Properties, UnwrapValue(value));
            return;
        }

        if (ApplicationWriters.TryGetValue(name, out var applicationWriter))
        {
            applicationWriter(document.ApplicationProperties, UnwrapValue(value));
            return;
        }

        throw new PSArgumentException($"'{name}' is not a supported Excel document property.");
    }

    private static object? UnwrapValue(object? value)
    {
        return value is PSObject psObject ? psObject.BaseObject : value;
    }

    private static string? ConvertToString(object? value)
    {
        value = UnwrapValue(value);
        return value == null ? null : LanguagePrimitives.ConvertTo<string>(value);
    }

    private static DateTimeOffset? ConvertToDateTime(object? value)
    {
        value = UnwrapValue(value);
        if (value == null)
        {
            return null;
        }

        if (value is DateTime dateTime)
        {
            return dateTime;
        }

        if (value is DateTimeOffset dateTimeOffset)
        {
            return dateTimeOffset;
        }

        return LanguagePrimitives.ConvertTo<DateTime>(value);
    }
}

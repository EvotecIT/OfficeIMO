using System.Collections;
using System.Management.Automation;
using OfficeIMO;
using PSWriteOffice.Models;

namespace PSWriteOffice.Foundation;

/// <summary>
/// The shared shape of Set-OfficeWordDocumentProperty and Set-OfficeExcelDocumentProperty: one typed parameter per built-in
/// and application property, and a hashtable for custom properties. Only parameters the caller supplies change the document.
/// </summary>
public abstract class OfficeDocumentPropertyCmdlet : OfficeCmdlet {
    /// <summary>Document title; an empty string clears it.</summary>
    [Parameter] public string? Title { get; set; }
    /// <summary>Document subject; an empty string clears it.</summary>
    [Parameter] public string? Subject { get; set; }
    /// <summary>Document author (the core Creator property); an empty string clears it.</summary>
    [Parameter] public string? Author { get; set; }
    /// <summary>Keywords; an empty string clears them.</summary>
    [Parameter] public string? Keywords { get; set; }
    /// <summary>Description, shown as Comments in Office; an empty string clears it.</summary>
    [Parameter] public string? Description { get; set; }
    /// <summary>Category; an empty string clears it.</summary>
    [Parameter] public string? Category { get; set; }
    /// <summary>Revision number; an empty string clears it.</summary>
    [Parameter] public string? Revision { get; set; }
    /// <summary>Name of the last person who modified the document; an empty string clears it.</summary>
    [Parameter] public string? LastModifiedBy { get; set; }
    /// <summary>Version; an empty string clears it.</summary>
    [Parameter] public string? Version { get; set; }
    /// <summary>Creation time.</summary>
    [Parameter] public DateTimeOffset? Created { get; set; }
    /// <summary>Last modification time.</summary>
    [Parameter] public DateTimeOffset? Modified { get; set; }
    /// <summary>Last print time.</summary>
    [Parameter] public DateTimeOffset? LastPrinted { get; set; }
    /// <summary>Company application property; an empty string clears it.</summary>
    [Parameter] public string? Company { get; set; }
    /// <summary>Manager application property; an empty string clears it.</summary>
    [Parameter] public string? Manager { get; set; }
    /// <summary>
    /// Custom properties as a hashtable of names and values. Text, Boolean, date, integer and floating-point values keep their type;
    /// other values are stored as text. A $null value removes the property.
    /// </summary>
    [Parameter, ValidateNotNull] public IDictionary? CustomProperty { get; set; }
    /// <summary>Return the updated document.</summary>
    [Parameter] public SwitchParameter PassThru { get; set; }

    /// <summary>Applies the supplied parameters to the document's property stores.</summary>
    private protected void Apply(OfficeDocumentProperties core, Action<string> setCompany, Action<string> setManager, OfficeCustomPropertyCollection custom) {
        var bound = MyInvocation.BoundParameters;
        if (bound.ContainsKey(nameof(Title))) core.Title = Title;
        if (bound.ContainsKey(nameof(Subject))) core.Subject = Subject;
        if (bound.ContainsKey(nameof(Author))) core.Author = Author;
        if (bound.ContainsKey(nameof(Keywords))) core.Keywords = Keywords;
        if (bound.ContainsKey(nameof(Description))) core.Description = Description;
        if (bound.ContainsKey(nameof(Category))) core.Category = Category;
        if (bound.ContainsKey(nameof(Revision))) core.Revision = Revision;
        if (bound.ContainsKey(nameof(LastModifiedBy))) core.LastModifiedBy = LastModifiedBy;
        if (bound.ContainsKey(nameof(Version))) core.Version = Version;
        if (bound.ContainsKey(nameof(Created))) core.Created = Created;
        if (bound.ContainsKey(nameof(Modified))) core.Modified = Modified;
        if (bound.ContainsKey(nameof(LastPrinted))) core.LastPrinted = LastPrinted;
        if (bound.ContainsKey(nameof(Company))) setCompany(Company ?? string.Empty);
        if (bound.ContainsKey(nameof(Manager))) setManager(Manager ?? string.Empty);
        if (CustomProperty == null) return;
        foreach (DictionaryEntry entry in CustomProperty) {
            string name = LanguagePrimitives.ConvertTo<string>(entry.Key);
            if (string.IsNullOrWhiteSpace(name)) throw new PSArgumentException("Custom property names can't be empty.", nameof(CustomProperty));
            object? value = entry.Value is PSObject wrapped ? wrapped.BaseObject : entry.Value;
            if (value == null) custom.Remove(name);
            else custom.Set(name, OfficeCustomProperty.FromValue(value));
        }
    }

    /// <summary>Lists the properties of the selected kinds whose names match the filter.</summary>
    internal static IEnumerable<OfficeDocumentPropertyInfo> Describe(OfficeDocumentProperties core, IEnumerable<KeyValuePair<string, object?>> application,
        OfficeCustomPropertyCollection custom, OfficeDocumentPropertyKind[]? kinds, string[]? names) {
        var selected = new HashSet<OfficeDocumentPropertyKind>(kinds ?? (OfficeDocumentPropertyKind[])Enum.GetValues(typeof(OfficeDocumentPropertyKind)));
        var patterns = names?.Select(name => new WildcardPattern(name, WildcardOptions.IgnoreCase)).ToArray();
        bool Matches(string name) => patterns == null || patterns.Any(pattern => pattern.IsMatch(name));
        var all = new List<OfficeDocumentPropertyInfo>();
        if (selected.Contains(OfficeDocumentPropertyKind.BuiltIn)) {
            (string Name, object? Value)[] builtIn = {
                (nameof(Title), core.Title), (nameof(Subject), core.Subject), (nameof(Author), core.Author), (nameof(Keywords), core.Keywords),
                (nameof(Description), core.Description), (nameof(Category), core.Category), (nameof(Revision), core.Revision),
                (nameof(LastModifiedBy), core.LastModifiedBy), (nameof(Version), core.Version), (nameof(Created), core.Created),
                (nameof(Modified), core.Modified), (nameof(LastPrinted), core.LastPrinted)
            };
            all.AddRange(builtIn.Select(item => new OfficeDocumentPropertyInfo(item.Name, OfficeDocumentPropertyKind.BuiltIn, item.Value)));
        }
        if (selected.Contains(OfficeDocumentPropertyKind.Application))
            all.AddRange(application.Select(item => new OfficeDocumentPropertyInfo(item.Key, OfficeDocumentPropertyKind.Application, item.Value)));
        if (selected.Contains(OfficeDocumentPropertyKind.Custom))
            all.AddRange(custom.Select(item => new OfficeDocumentPropertyInfo(item.Key, OfficeDocumentPropertyKind.Custom, item.Value.Value, item.Value.PropertyType.ToString())));
        return all.Where(item => Matches(item.Name));
    }
}

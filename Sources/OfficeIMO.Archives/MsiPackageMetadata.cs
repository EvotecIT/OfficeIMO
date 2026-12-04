namespace OfficeIMO.Archives;

/// <summary>Passive metadata from an ordinary Windows Installer database.</summary>
public sealed class MsiPackageMetadata {
    internal MsiPackageMetadata(IReadOnlyDictionary<string, string> properties, MsiPackageSummary? summary,
        IReadOnlyList<MsiCustomActionEntry> customActions) {
        Properties = properties; Summary = summary; CustomActions = customActions;
    }

    /// <summary>Authored Property table values, with case-sensitive keys and no runtime substitutions.</summary>
    public IReadOnlyDictionary<string, string> Properties { get; }
    /// <summary>Authored ProductName, when present.</summary>
    public string? ProductName => GetProperty("ProductName");
    /// <summary>Authored ProductVersion, when present.</summary>
    public string? ProductVersion => GetProperty("ProductVersion");
    /// <summary>Authored Manufacturer, when present.</summary>
    public string? Manufacturer => GetProperty("Manufacturer");
    /// <summary>Authored ProductCode, when present.</summary>
    public string? ProductCode => GetProperty("ProductCode");
    /// <summary>Authored UpgradeCode, when present.</summary>
    public string? UpgradeCode => GetProperty("UpgradeCode");
    /// <summary>Authored ALLUSERS value. The effective install scope depends on the installation context.</summary>
    public string? AllUsers => GetProperty("ALLUSERS");
    /// <summary>Summary information when requested and present.</summary>
    public MsiPackageSummary? Summary { get; }
    /// <summary>Authored CustomAction rows in table order, or empty when absent or omitted.</summary>
    public IReadOnlyList<MsiCustomActionEntry> CustomActions { get; }

    private string? GetProperty(string name) => Properties.TryGetValue(name, out string? value) ? value : null;
}

/// <summary>Selected authored fields from the MSI SummaryInformation property set.</summary>
public sealed class MsiPackageSummary {
    internal MsiPackageSummary(string? author, string? comments, string? revision, string? template,
        DateTime? createdUtc, DateTime? lastSavedUtc) {
        Author = author; Comments = comments; RevisionNumber = revision; Template = template;
        CreatedUtc = createdUtc; LastSavedUtc = lastSavedUtc;
    }

    /// <summary>Author string.</summary>
    public string? Author { get; }
    /// <summary>Comments string.</summary>
    public string? Comments { get; }
    /// <summary>Authored revision string, normally the package code in an MSI database.</summary>
    public string? RevisionNumber { get; }
    /// <summary>Authored platform and language template string.</summary>
    public string? Template { get; }
    /// <summary>Creation time in UTC.</summary>
    public DateTime? CreatedUtc { get; }
    /// <summary>Last save time in UTC.</summary>
    public DateTime? LastSavedUtc { get; }
}

/// <summary>One inert CustomAction table row. Source and target are authored data.</summary>
public sealed class MsiCustomActionEntry {
    internal MsiCustomActionEntry(string action, int type, string? source, string? target, int? extendedType) {
        Action = action; Type = type; Source = source; Target = target; ExtendedType = extendedType;
    }

    /// <summary>Authored action identifier.</summary>
    public string Action { get; }
    /// <summary>Authored action type flags.</summary>
    public int Type { get; }
    /// <summary>Authored source reference, when present.</summary>
    public string? Source { get; }
    /// <summary>Authored target text, when present, without evaluating it.</summary>
    public string? Target { get; }
    /// <summary>Additional authored type flags, when present.</summary>
    public int? ExtendedType { get; }
}
